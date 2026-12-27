using System.Security.Cryptography;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using CRT;
using Handlers.Collections;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "Collect captures into" in the component info window (ComponentInfoWindow.Collections.cs): the board's collections to pick
// from once there is an oscilloscope, a new one made for the board - and, since 2026-12-06, "Capture into collection" on the same
// line opening the virtual oscilloscope on the image shown (ComponentInfoWindow.CaptureButtons.cs, CollectionCaptureHost): an image
// or a deep capture chosen there, each capture added to the collection picked with the settings it was taken with, and no baseline
// beside the screen. The window itself captures nothing and sets the oscilloscope by no key any more.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class ComponentInfoWindowCollectionsTests : IDisposable
{
    private const string BoardKey = "Commodore 64|250407";

    private readonly TempWorkspace thisWorkspace = new();

    private readonly CollectionStore thisStore;

    private readonly List<string> thisOpened = [];

    // The oscilloscope connected: 50us, 2V and 1V as it is set, a screen any collection takes - and no deep capture to offer until
    // a test says so.
    private readonly FakeBaselineScope thisScope = new()
    {
        Settings = new ScopeSettingsReading(50e-6, 2, 1),
        Screen = CRT.Data.Tests.TestPng.Rgb(16, 10),
    };

    public ComponentInfoWindowCollectionsTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        UserSettings.EnableNetworkConnectedOscilloscopeTab = true;
        this.thisStore = new CollectionStore(this.thisWorkspace.Path_("collections"));
    }

    // An EMPTY file, never a missing one: LoadFrom keeps the settings in memory when there is no file, and the oscilloscope
    // tab and the collections picked would reach the next test (code review, 2026-11-27).
    public void Dispose()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        this.thisWorkspace.Dispose();
    }

    // Whether the host refuses the virtual oscilloscope now - an update downloading.
    private bool thisRefusesVirtualScope;

    private CollectionContext Context() =>
        new(
            this.thisStore,
            BoardKey,
            "Commodore 64",
            "250407",
            "PAL",
            this.thisOpened.Add,
            OscilloscopeName: () => "Rigol | DS2202A",
            Scope: () => this.thisScope,
            RefusesVirtualScope: () => this.thisRefusesVirtualScope);

    // A popup of U8, its oscilloscope session seen.
    private ComponentInfoWindow Popup(bool sessionSeen = true)
    {
        var window = new ComponentInfoWindow();

        window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [], [], [], "PAL",
            Path.GetTempPath(), [], string.Empty, string.Empty);
        window.UseCollections(this.Context());
        window.UpdateOscilloscopeSessionTitleState(sessionSeen, sessionSeen);

        return window;
    }

    private static readonly ComponentImageEntry Pin3 = new() { BoardLabel = "U8", Pin = "3", Name = "D0", File = "Scope baseline/U8_12_RAS.png" };

    private static readonly ComponentImageEntry Pin12 = new() { BoardLabel = "U8", Pin = "12", Name = "/RAS", File = "Scope baseline/U8_12_RAS.png" };

    private LocalCollection PickedCollection()
    {
        LocalCollection collection = this.thisStore.Create("Commodore 64", "250407", null, "No picture", DateTimeOffset.UtcNow)!;
        UserSettings.SetCollectionOfBoard(BoardKey, collection.LocalId);
        return collection;
    }

    // An oscilloscope whose memory CRT reads: live on the screen, and a recording of a square wave for a deep capture.
    private void OfferDeepCapture()
    {
        WaveformPreamble screen = WaveformPreamble.TryParse("0,0,1400,1,1e-08,-7e-06,0,4e-02,-76,127")!;
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 0.75, "POS", "TD", [new VirtualScopeChannelSettings(1, 1, 0, "DC", screen)]);
        byte[] codes = Enumerable.Repeat((byte)60, 1400).ToArray();

        this.thisScope.DeepCapture = SimulatedRigol.Ds2202A;
        this.thisScope.LiveFrames.Add(new VirtualScopeFrame(settings, [new VirtualScopeChannel(settings.Channels[0], codes, screen.VoltsOf(codes))]));
        this.thisScope.DeepResult = new DeepCaptureResult(RecordingTrace.Read(CRT.Data.Tests.TestRecording.Of(), out _), null);
    }

    private static Button Find(ComponentInfoWindow window, string name) => window.FindControl<Button>(name)!;

    private static void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

    // ###########################################################################################
    // A popup of U8 shown, with the baselines of pins 3 and 12 - pin 3's shown first - their picture on disk; its oscilloscope session
    // seen, and active when `session`.
    // ###########################################################################################
    private async Task<ComponentInfoWindow> PopupShowingBaselinesAsync(bool session = true)
    {
        string root = this.thisWorkspace.Path_("Data-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(root, "Scope baseline"));
        File.WriteAllBytes(Path.Combine(root, "Scope baseline", "U8_12_RAS.png"), FakeBaselineScope.Png);

        var window = new ComponentInfoWindow();

        window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [Pin3, Pin12], [], [], "PAL", root, [], string.Empty, string.Empty);
        window.UseCollections(this.Context());
        window.UpdateOscilloscopeSessionTitleState(true, session);
        window.Show();

        ListBox thumbnails = window.FindControl<ListBox>("ThumbnailList")!;

        await Until(() => thumbnails.SelectedItem is not null, "The baselines are never shown.");
        return window;
    }

    // The image shown: pin 12's.
    private static void ShowPin12(ComponentInfoWindow window) => window.FindControl<ListBox>("ThumbnailList")!.SelectedIndex = 1;

    private static async Task Until(Func<bool> condition, string what)
    {
        for (int attempt = 0; attempt < 300 && !condition(); attempt++)
        {
            Dispatcher.UIThread.RunJobs();
            await Task.Delay(10);
        }

        Assert.True(condition(), what);
    }

    // "Capture into collection" pressed: the virtual oscilloscope open on the image shown, its page never shown.
    private static BaselineCaptureWindow OpenCapturing(ComponentInfoWindow window)
    {
        Button button = Find(window, "CaptureIntoCollectionButton");
        Assert.True(button.IsEnabled, $"[{ToolTip.GetTip(button)}]");

        Click(button);
        Dispatcher.UIThread.RunJobs();

        BaselineCaptureWindow page = window.CollectionCaptureForTests!;
        Assert.NotNull(page);
        Assert.NotNull(page.RunWindowForTests);
        return page;
    }

    private static T OnScope<T>(BaselineCaptureWindow page, string name) where T : Control => page.RunWindowForTests!.GetControl<T>(name);

    // ---- the line ---------------------------------------------------------------------------------

    // ###########################################################################################
    // "Have the "Capture into collection" in same line as the "Manage collection", having then only one line for this. Remove the text
    // "Enter captures the os..."" and "Remove the two options for "Capture as"" (owner requests, 2026-12-06) - and with the window's own
    // capturing, its banner and "Numpad controls oscilloscope" went.
    // ###########################################################################################
    [Fact]
    public void The_collection_row_is_one_line_and_the_window_captures_nothing_itself()
    {
        UiTest.Run(() =>
        {
            this.PickedCollection();
            ComponentInfoWindow window = this.Popup();

            Button manage = Find(window, "ShowCollectionButton");
            Button capture = Find(window, "CaptureIntoCollectionButton");

            // One panel of the two, "Manage collection" first: beside the drop-down on one line where the row has the room for it,
            // else the two together under the drop-down rather than over it and past the window's edge (code review, 2026-12-10;
            // The_row_fits_its_column_with_the_buttons_beside_the_drop_down_or_under_it).
            Panel buttons = Assert.IsAssignableFrom<Panel>(manage.Parent);
            Assert.Same(buttons, capture.Parent);
            Assert.True(buttons.Children.IndexOf(capture) > buttons.Children.IndexOf(manage));

            foreach (string gone in new[]
            {
                "CaptureKindRow", "CaptureKindHint", "CaptureScreenButton", "CaptureDeepButton", "NumpadOscilloscopeRow", "NumpadOscilloscopeSwitch",
                "CapturedScopeImageBorder", "AttachCapturedImageButton", "TakeOutOfCollectionButton", "FetchScopeImageOverlayBorder",
            })
            {
                Assert.Null(window.FindControl<Control>(gone));
            }
        });
    }

    // ###########################################################################################
    // "I do no longer want this window to control the oscilloscope with the keyboard" (owner request, 2026-12-06): with the oscilloscope
    // connected - where "Numpad controls oscilloscope", on by default, took them until then - the numpad's digits pick a pin as the top
    // row's do, and Enter goes to the first image, capturing nothing.
    // ###########################################################################################
    [Fact]
    public async Task With_the_oscilloscope_connected_the_numpad_picks_a_pin_and_Enter_captures_nothing()
    {
        this.PickedCollection();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            ListBox thumbnails = window.FindControl<ListBox>("ThumbnailList")!;

            void Hit(Key key) => window.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = key });

            Hit(Key.NumPad1);
            Hit(Key.NumPad2);
            Assert.Equal(1, thumbnails.SelectedIndex);

            Hit(Key.Enter);
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(0, thumbnails.SelectedIndex);
            Assert.Equal(0, this.thisScope.Captures);
            Assert.Null(window.CollectionCaptureForTests);

            window.Close();
        });
    }

    // Pressable only with the oscilloscope connected, a collection picked and an image of a pin shown - why not said on it.
    [Fact]
    public async Task Capture_into_collection_waits_for_an_oscilloscope_a_collection_and_an_image()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow noCollection = await this.PopupShowingBaselinesAsync();
            Assert.False(Find(noCollection, "CaptureIntoCollectionButton").IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsCollectionTip, ToolTip.GetTip(Find(noCollection, "CaptureIntoCollectionButton")));
            noCollection.Close();

            this.PickedCollection();

            Button noImage = Find(this.Popup(), "CaptureIntoCollectionButton");
            Assert.False(noImage.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsPinTip, ToolTip.GetTip(noImage));

            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync(session: false);
            Button button = Find(window, "CaptureIntoCollectionButton");
            Assert.False(button.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsScopeTip, ToolTip.GetTip(button));

            window.UpdateOscilloscopeSessionTitleState(true, true);
            Assert.True(button.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureIntoCollectionTip, ToolTip.GetTip(button));

            window.Close();
        });
    }

    // ---- the virtual oscilloscope ---------------------------------------------------------------------

    // ###########################################################################################
    // "Clicking "Capture into collection" should call the "virtual oscilloscope"" and "if it is called via the "Capture into collection",
    // then it should not show the current and active baseline at the right-side" (owner requests, 2026-12-06): the virtual oscilloscope
    // alone, on the image shown - "Capture as" in it, no baseline beside the screen, no pin before or after - and pressed again on the
    // same image, the one open. It goes with the window, and with another component shown.
    // ###########################################################################################
    [Fact]
    public async Task Capture_into_collection_opens_the_virtual_oscilloscope_alone_on_the_image_shown()
    {
        this.PickedCollection();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            ShowPin12(window);

            BaselineCaptureWindow page = OpenCapturing(window);
            BaselineRunWindow scope = page.RunWindowForTests!;

            Assert.False(page.IsVisible);
            Assert.True(scope.IsVisible);
            Assert.Same(page, window.CollectionCaptureForTests);
            Assert.Same(Pin12, window.CollectionCaptureHostForTests!.Shown);
            Assert.Equal("12", page.CurrentForTests!.Step.PinText);
            Assert.Contains("U8", scope.Title, StringComparison.Ordinal);

            Assert.False(OnScope<Border>(page, "BaselineFrame").IsVisible);
            Assert.False(OnScope<Button>(page, "PreviousButton").IsVisible);
            Assert.False(OnScope<Button>(page, "NextButton").IsVisible);
            Assert.True(OnScope<Button>(page, "ImageModeButton").IsVisible);
            Assert.True(OnScope<Button>(page, "DeepModeButton").IsVisible);
            Assert.Equal(ComponentPaneWording.RunKeys(imageCapture: true, pins: false).Select(key => key.Keys), scope.KeysShownForTests());

            // Its "Capture" says where a capture goes - the collection, never a draft.
            Assert.Equal(ComponentPaneWording.CaptureIntoCollectionTip, ToolTip.GetTip(OnScope<Button>(page, "CaptureButton")));

            // Pressed again on the same image: the one open.
            Click(Find(window, "CaptureIntoCollectionButton"));
            Assert.Same(page, window.CollectionCaptureForTests);

            // Another component shown: it goes - it captures for this one's image.
            window.SetComponent("U9", "U9", [new ComponentEntry { BoardLabel = "U9", Category = "IC" }], [], [], [], "PAL",
                Path.GetTempPath(), [], string.Empty, string.Empty);
            Assert.True(page.IsClosedForTests);
            Assert.False(scope.IsVisible);
            Assert.Null(window.CollectionCaptureForTests);

            window.Close();
        });
    }

    // ###########################################################################################
    // *** NOTHING OPENS THE VIRTUAL OSCILLOSCOPE WHILE THE HOST REFUSES IT - AN UPDATE DOWNLOADING (code review loop, 2026-12-11). ***
    // Only "Capture new baseline" asked: "Capture into collection" opened it under the download, and what was being captured there the
    // restart threw away unasked.
    // ###########################################################################################
    [Fact]
    public async Task Capture_into_collection_opens_nothing_while_the_host_refuses_the_virtual_oscilloscope()
    {
        this.PickedCollection();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();

            this.thisRefusesVirtualScope = true;
            Click(Find(window, "CaptureIntoCollectionButton"));
            Dispatcher.UIThread.RunJobs();
            Assert.Null(window.CollectionCaptureForTests);

            // Allowed again, it opens.
            this.thisRefusesVirtualScope = false;
            BaselineCaptureWindow page = OpenCapturing(window);
            Assert.False(page.IsClosedForTests);

            window.Close();
        });
    }

    // ###########################################################################################
    // *** THE SAME LABEL ON ANOTHER BOARD IS ANOTHER COMPONENT (code review, 2026-12-07). *** CRT keeps one popup as other
    // boards are shown, and only a label that differed closed the virtual oscilloscope - so U8 of another board shown in it
    // left it open, capturing into the first board's collection for an image no longer shown.
    // ###########################################################################################
    [Fact]
    public async Task The_same_label_on_another_board_closes_the_virtual_oscilloscope()
    {
        this.PickedCollection();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            BaselineCaptureWindow page = OpenCapturing(window);
            BaselineRunWindow scope = page.RunWindowForTests!;

            window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [], [], [], "PAL",
                Path.GetTempPath(), [], string.Empty, "Commodore/C64/250425/board.json");

            Assert.True(page.IsClosedForTests);
            Assert.False(scope.IsVisible);
            Assert.Null(window.CollectionCaptureForTests);

            window.Close();
        });
    }

    // Closed by hand, the popup lets go of it; the popup closed, it goes.
    [Fact]
    public async Task The_virtual_oscilloscope_closed_by_hand_or_with_the_popup_is_let_go_of()
    {
        this.PickedCollection();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();

            BaselineCaptureWindow first = OpenCapturing(window);
            first.RunWindowForTests!.Close();
            Dispatcher.UIThread.RunJobs();

            Assert.True(first.IsClosedForTests);
            Assert.Null(window.CollectionCaptureForTests);

            BaselineCaptureWindow second = OpenCapturing(window);
            BaselineRunWindow scope = second.RunWindowForTests!;
            Assert.NotSame(first, second);

            window.Close();
            Dispatcher.UIThread.RunJobs();

            Assert.True(second.IsClosedForTests);
            Assert.False(scope.IsVisible);
        });
    }

    // ###########################################################################################
    // An image capture: the oscilloscope's screen added to the collection picked as it is taken - its pin and signal the image shown's,
    // the settings read back, the oscilloscope connected and the drawn pinout the window showed - and the screen then shows it.
    // Captured again, another; the very same screen again is said, and kept once.
    // ###########################################################################################
    [Fact]
    public async Task An_image_capture_goes_into_the_collection_picked_with_its_settings()
    {
        LocalCollection collection = this.PickedCollection();
        byte[] pinout = CRT.Data.Tests.TestPng.Rgb(20, 12, seed: 7);
        string pinoutSha = Convert.ToHexStringLower(SHA256.HashData(pinout));

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();

            // The drawn pinout, pictured - the headless platform draws nothing of its own (owner request, 2026-11-27).
            window.PinoutPictureOverrideForTests = () => pinout;
            ShowPin12(window);

            BaselineCaptureWindow page = OpenCapturing(window);
            Assert.True(await page.CaptureCurrentAsync());

            LocalCapture kept = Assert.Single(this.thisStore.Find(collection.LocalId)!.Captures);

            Assert.Equal(("U8", "12", "/RAS"), (kept.ComponentLabel, kept.Pin, kept.SignalName));
            Assert.Equal(("50us", "2V", "1V"), (kept.TimePerDivision, kept.VoltsPerDivision, kept.TriggerLevel));
            Assert.Equal("Rigol | DS2202A", kept.Oscilloscope);
            Assert.Equal(pinoutSha, kept.PinoutSha256);
            Assert.Null(kept.RecordingSha256);
            Assert.Equal(this.thisScope.Screen, this.thisStore.ReadFile(collection.LocalId, kept.Sha256));

            // The screen shows it, as the collection keeps it.
            Assert.Equal(this.thisStore.CapturePath(collection.LocalId, kept.Sha256), page.CurrentForTests!.Row!.Committed.File);

            // Another screen: a second capture, the latest shown.
            this.thisScope.Screen = CRT.Data.Tests.TestPng.Rgb(16, 10, seed: 5);
            Assert.True(await page.CaptureCurrentAsync());
            LocalCapture second = this.thisStore.Find(collection.LocalId)!.Captures[^1];
            Assert.Equal(2, this.thisStore.Find(collection.LocalId)!.Captures.Count);
            Assert.Equal(this.thisStore.CapturePath(collection.LocalId, second.Sha256), page.CurrentForTests!.Row!.Committed.File);

            // The very same screen again: kept once, and said.
            Assert.False(await page.CaptureCurrentAsync());
            Assert.Equal(2, this.thisStore.Find(collection.LocalId)!.Captures.Count);
            Assert.Contains("already", OnScope<TextBlock>(page, "ProblemText").Text, StringComparison.Ordinal);

            window.Close();
        });
    }

    // What the server would refuse is said at the capture (CollectionPng), and kept out.
    [Fact]
    public async Task A_screen_no_collection_takes_is_said_and_kept_out()
    {
        LocalCollection collection = this.PickedCollection();
        this.thisScope.Screen = [1, 2, 3];

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            BaselineCaptureWindow page = OpenCapturing(window);

            Assert.False(await page.CaptureCurrentAsync());
            Assert.Empty(this.thisStore.Find(collection.LocalId)!.Captures);
            Assert.Equal($"Not added to [No picture]: {CollectionPng.NotAPicture}", OnScope<TextBlock>(page, "ProblemText").Text);

            window.Close();
        });
    }

    // ###########################################################################################
    // A deep capture: "Deep capture" chosen in the virtual oscilloscope - remembered for every collection's capturing - the oscilloscope
    // live before it, its memory captured and added as the picture drawn from the recording and the recording, with the settings it
    // was captured with; replayed on the screen once taken. "Set view as thumbnail" then draws its picture by the view shown.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_goes_into_the_collection_with_its_recording_and_is_replayed()
    {
        LocalCollection collection = this.PickedCollection();
        this.OfferDeepCapture();
        DeepTrace trace = this.thisScope.DeepResult.Trace!;

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            ShowPin12(window);

            BaselineCaptureWindow page = OpenCapturing(window);
            Assert.False(UserSettings.CollectionDeepCapture);

            Click(OnScope<Button>(page, "DeepModeButton"));
            Assert.True(UserSettings.CollectionDeepCapture);
            Assert.Contains("Selected", OnScope<Button>(page, "DeepModeButton").Classes);
            Assert.True(page.IsLiveForTests);

            Assert.True(await page.CaptureCurrentAsync());

            LocalCapture kept = Assert.Single(this.thisStore.Find(collection.LocalId)!.Captures);
            Assert.True(kept.IsDeep);
            Assert.Equal(("U8", "12"), (kept.ComponentLabel, kept.Pin));
            Assert.Equal(("200us", "1V", "1.5V"), (kept.TimePerDivision, kept.VoltsPerDivision, kept.TriggerLevel));
            Assert.Equal(RecordingTrace.Write(trace), this.thisStore.ReadFile(collection.LocalId, kept.RecordingSha256!));
            Assert.Equal(RecordingPicture.PngOf(trace, null), this.thisStore.ReadFile(collection.LocalId, kept.Sha256));
            Assert.Equal(1, this.thisScope.DeepCaptures);
            Assert.True(page.IsReplayForTests);

            // "Set view as thumbnail" on it - a collection's capture is no baseline.
            Button setView = OnScope<Button>(page, "SetThumbnailButton");
            Assert.Equal(ComponentPaneWording.SetViewAsThumbnail, setView.Content);

            ComponentPaneBaselineRow row = page.CurrentForTests!.Row!;
            CollectionCaptureHost host = window.CollectionCaptureHostForTests!;
            ReplayView zoomed = ReplayView.Of(trace) with { SecondsPerDivision = ReplayView.Of(trace).SecondsPerDivision / 2 };
            string view = zoomed.PictureOf(trace, 0);

            ((IBaselineCaptureHost)host).SetThumbnailView(row, view, zoomed.Settings, trace, _ => { });
            await host.SetViewWork;

            LocalCapture viewed = Assert.Single(this.thisStore.Find(collection.LocalId)!.Captures);
            Assert.Equal(view, viewed.RecordingView);
            Assert.Equal(RecordingPicture.PngOf(trace, view), this.thisStore.ReadFile(collection.LocalId, viewed.Sha256));
            Assert.Equal(this.thisStore.CapturePath(collection.LocalId, viewed.Sha256), row.File);

            window.Close();
            await page.LiveLoopForTests;
        });
    }

    // ---- picking a collection ------------------------------------------------------------------------

    private static List<string> Choices(ComponentInfoWindow window) =>
        window.FindControl<ComboBox>("CollectionComboBox")!.Items.Cast<object>().Select(item => item.ToString()!).ToList();

    [Fact]
    public void The_row_shows_once_there_is_an_oscilloscope_to_capture_from()
    {
        UiTest.Run(() =>
        {
            Assert.False(this.Popup(sessionSeen: false).FindControl<Border>("CollectionRow")!.IsVisible);

            ComponentInfoWindow window = this.Popup();

            Assert.True(window.FindControl<Border>("CollectionRow")!.IsVisible);
            Assert.Equal([ComponentInfoWindow.NoCollectionChoice, ComponentInfoWindow.NewCollectionChoice], Choices(window));
            Assert.False(window.FindControl<Button>("ShowCollectionButton")!.IsEnabled);
        });
    }

    // ###########################################################################################
    // THE ROW FITS ITS COLUMN: "Manage collection" and "Capture into collection" beside the drop-down, or under it where beside they
    // would squeeze it (code review, 2026-12-10). At the popup's first size the row needed some 490 px of a column of 314: the
    // drop-down sat at its least width over the next button and "Capture into collection" ran past the window's edge. Twice a real
    // width, as the headless font is twice as wide: 1360 is the first size, where the buttons go under and nothing overlaps or
    // leaves the row; wide, they stay beside the drop-down. Under, the drop-down takes the room they leave, to the row's end (code
    // review, 2026-12-10: it stopped 6 px short, misaligned with everything under it).
    // ###########################################################################################
    [Theory]
    [InlineData(1360, false)]
    [InlineData(2400, true)]
    public void The_row_fits_its_column_with_the_buttons_beside_the_drop_down_or_under_it(double width, bool beside)
    {
        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();
            window.Width = width;
            window.Show();
            LaidOut(window);

            (Grid row, Control[] parts) = CollectionRow(window);
            Control combo = parts[1];

            AssertNothingLeavesOrOverlaps(row, parts);
            Assert.True(combo.Bounds.Width >= ComponentInfoWindow.CollectionPickKeepsAtLeast, $"The drop-down is {combo.Bounds.Width:F0} px");
            Assert.Equal(beside, InRow(row, parts[3]).Y < InRow(row, combo).Bottom);

            if (!beside)
            {
                Assert.Equal(row.Bounds.Width, InRow(row, combo).Right, 0.5);
            }

            window.Close();
        });
    }

    // ###########################################################################################
    // THE INFO COLUMN DRAGGED NARROW at the popup's splitter (code review, 2026-12-10): the buttons under it, the drop-down still got
    // the row less the label, and under its least width its arrow ran past the window's edge. With less than the label, the gap and
    // CollectionPickKeepsAtLeast, the label stands over the drop-down, the buttons under both - here a row 60 px wider than the label.
    // ###########################################################################################
    [Fact]
    public void On_a_narrow_column_the_label_stands_over_the_drop_down()
    {
        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();
            window.Width = 1360;
            window.Show();
            LaidOut(window);

            (Grid row, Control[] parts) = CollectionRow(window);
            Control label = parts[0];
            Control combo = parts[1];
            ColumnDefinition infoColumn = window.FindControl<Grid>("RootGrid")!.ColumnDefinitions[2];
            double wanted = label.DesiredSize.Width + 60;

            // As the splitter leaves it - the info column a width of its own - narrowed until the row is as wide as wanted.
            for (int attempt = 0; attempt < 3 && Math.Abs(row.Bounds.Width - wanted) > 0.5; attempt++)
            {
                infoColumn.Width = new GridLength(infoColumn.ActualWidth - (row.Bounds.Width - wanted));
                LaidOut(window);
            }

            Assert.Equal(wanted, row.Bounds.Width, 0.5);
            AssertNothingLeavesOrOverlaps(row, parts);
            Assert.True(InRow(row, label).Bottom <= InRow(row, combo).Y + 0.5, $"The label at {InRow(row, label)} is not over the drop-down at {InRow(row, combo)}");
            Assert.Equal(row.Bounds.Width, combo.Bounds.Width, 0.5);
            Assert.True(InRow(row, parts[2]).Y >= InRow(row, combo).Bottom, "The buttons are not under the drop-down");

            window.Close();
        });
    }

    private static void LaidOut(Window window)
    {
        for (int pass = 0; pass < 3; pass++)
        {
            Dispatcher.UIThread.RunJobs();
            window.UpdateLayout();
        }
    }

    // The row, and its label, drop-down, "Manage collection" and "Capture into collection".
    private static (Grid Row, Control[] Parts) CollectionRow(ComponentInfoWindow window)
    {
        Grid row = window.FindControl<Grid>("CollectionRowGrid")!;

        return (row,
        [
            row.Children.OfType<TextBlock>().First(text => text.Classes.Contains("CollectionLabel")),
            window.FindControl<ComboBox>("CollectionComboBox")!,
            Find(window, "ShowCollectionButton"),
            Find(window, "CaptureIntoCollectionButton"),
        ]);
    }

    private static Rect InRow(Grid row, Control part) => new(part.TranslatePoint(default, row)!.Value, part.Bounds.Size);

    private static void AssertNothingLeavesOrOverlaps(Grid row, Control[] parts)
    {
        foreach (Control part in parts)
        {
            Rect place = InRow(row, part);
            Assert.True(
                place.X >= -0.5 && place.Right <= row.Bounds.Width + 0.5,
                $"{part.Name ?? "The label"} stands from {place.X:F0} to {place.Right:F0} in a row {row.Bounds.Width:F0} px wide");

            foreach (Control other in parts.Where(other => !ReferenceEquals(other, part)))
            {
                Assert.False(
                    place.Intersects(InRow(row, other)),
                    $"{part.Name ?? "The label"} at {place} overlaps {other.Name ?? "the label"} at {InRow(row, other)}");
            }
        }
    }

    [Fact]
    public void A_new_collection_is_made_for_the_board_named_after_the_component_and_stays_picked()
    {
        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();
            var box = window.FindControl<ComboBox>("CollectionComboBox")!;

            box.SelectedItem = box.Items.Cast<ComponentInfoWindow.CollectionChoice>().Single(choice => choice.IsNew);

            LocalCollection made = Assert.Single(this.thisStore.OfBoard("Commodore 64", "250407"));

            Assert.StartsWith("U8 captures, ", made.Title, StringComparison.Ordinal);
            Assert.Equal("PAL", made.Region);
            Assert.Equal(made.LocalId, UserSettings.CollectionOfBoard(BoardKey));
            Assert.Equal($"{made.Title} (0 captures)", box.SelectedItem?.ToString());

            // Another popup of the board - another component, another day - fills the same one.
            Assert.Equal($"{made.Title} (0 captures)", this.Popup().FindControl<ComboBox>("CollectionComboBox")!.SelectedItem?.ToString());

            var show = window.FindControl<Button>("ShowCollectionButton")!;

            Assert.True(show.IsEnabled);
            show.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.Equal([made.LocalId], this.thisOpened);
        });
    }

    // The choices are shown again at every push of the oscilloscope's state and as the comment check answers - never under an
    // open list, whose item clicked would be another: they wait for it to close (code review, 2026-11-27).
    [Fact]
    public void The_choices_wait_while_the_list_is_open()
    {
        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();
            var box = window.FindControl<ComboBox>("CollectionComboBox")!;

            window.Show();

            try
            {
                box.IsDropDownOpen = true;
                Assert.True(box.IsDropDownOpen);

                LocalCollection made = this.thisStore.Create("Commodore 64", "250407", null, "No picture", DateTimeOffset.UtcNow)!;
                window.ShowCollectionChoices();

                Assert.Equal([ComponentInfoWindow.NoCollectionChoice, ComponentInfoWindow.NewCollectionChoice], Choices(window));

                box.IsDropDownOpen = false;

                Assert.Equal([ComponentInfoWindow.NoCollectionChoice, $"{made.Title} (0 captures)", ComponentInfoWindow.NewCollectionChoice], Choices(window));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pick is made from the open list: the arrow keys on the closed drop-down step nothing - each pass over "New collection"
    // made an empty collection, picked for the board (code review, 2026-11-27). A baseline shown: off a pin the drop-down is greyed
    // out (owner request, 2026-12-08), and takes no keyboard at all.
    [Fact]
    public async Task The_arrow_keys_on_the_closed_list_make_no_collection()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupShowingBaselinesAsync();
            var box = window.FindControl<ComboBox>("CollectionComboBox")!;

            try
            {
                Assert.True(box.Focus());

                for (int i = 0; i < 3; i++)
                    Avalonia.Headless.HeadlessWindowExtensions.KeyPress(window, Key.Down, RawInputModifiers.None, PhysicalKey.ArrowDown, keySymbol: null);

                Assert.False(box.IsDropDownOpen);
                Assert.Empty(this.thisStore.OfBoard("Commodore 64", "250407"));
                Assert.Equal(ComponentInfoWindow.NoCollectionChoice, box.SelectedItem?.ToString());
            }
            finally
            {
                window.Close();
            }
        });
    }

    // ###########################################################################################
    // Owner request, 2026-11-29: "it works alike the application, where I both dynamically can choose a pin from the table or
    // the IC view. Also do show the other information in component info window, like files and links for the component" - the
    // facts a capture takes along hold where each pin is on the drawn pinout, as parts of the drawing, and the replacement parts
    // and links the window lists. A link that is no web address, and a file whose bytes are stored under no checksum (a name of
    // its own), are left out: the page could open neither.
    // ###########################################################################################
    [Fact]
    public void A_capture_takes_along_where_the_pins_are_and_the_window_s_replacement_parts_and_links()
    {
        UiTest.Run(() =>
        {
            var window = new ComponentInfoWindow();
            List<ComponentPinEntry> pins = Enumerable.Range(1, 16)
                .Select(pin => new ComponentPinEntry { BoardLabel = "U9", Pin = pin.ToString(System.Globalization.CultureInfo.InvariantCulture), Name = $"P{pin}", Direction = "Input" })
                .ToList();

            window.SetComponent(
                "U9",
                "U9",
                [new ComponentEntry { BoardLabel = "U9", Category = "IC", TechnicalNameOrValue = "4164", Package = "DIP-16" }],
                [],
                [new ComponentLocalFileEntry { BoardLabel = "U9", Name = "Datasheet", File = "Datasheets/4164.pdf" }],
                [
                    new ComponentLinkEntry { BoardLabel = "U9", Name = "The 4164 explained", Url = "https://example.com/4164" },
                    new ComponentLinkEntry { BoardLabel = "U9", Name = "No web address", Url = "ftp://example.com/4164" }
                ],
                "PAL",
                this.thisWorkspace.Path_("data"),
                [],
                string.Empty,
                string.Empty,
                pins: pins,
                replacements: [new ComponentReplacementEntry { BoardLabel = "U9", PartNumber = "4164-15", Kind = "Drop-in replacement" }]);

            window.Show();

            try
            {
                Dispatcher.UIThread.RunJobs();

                CollectionComponent component = window.ComponentShownForCollection()!;
                IReadOnlyList<CollectionPinArea> areas = component.PinoutAreas!;

                Assert.Equal(Enumerable.Range(1, 16), areas.Select(area => area.Pin).Order());
                Assert.All(areas, area => Assert.True(area.X >= 0 && area.Y >= 0 && area.X + area.Width <= 1.001 && area.Y + area.Height <= 1.001));

                // Pin 1 at the top of the left side, pin 2 under it, pin 16 across from pin 1 - as the drawing has them.
                CollectionPinArea one = areas.Single(area => area.Pin == 1), two = areas.Single(area => area.Pin == 2), sixteen = areas.Single(area => area.Pin == 16);

                Assert.True(two.Y > one.Y);
                Assert.True(sixteen.X > one.X + one.Width);
                Assert.Equal(one.Y, sixteen.Y, precision: 3);

                Assert.Equal(new CollectionLink("The 4164 explained", "https://example.com/4164"), Assert.Single(component.Links!));
                Assert.Equal(new CollectionReplacement("4164-15 - Drop-in replacement", null), Assert.Single(component.Replacements!));
                Assert.Null(component.Files);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A new collection is of the region THIS popup shows - its own buttons switch it, and the context's is what Main showed as
    // the popup opened (code review, 2026-11-27: an NTSC popup's collection read "(PAL)" on its page).
    [Fact]
    public void A_new_collection_is_of_the_region_the_popup_shows()
    {
        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();
            window.FindControl<Button>("NtscRegionButton")!.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));

            var box = window.FindControl<ComboBox>("CollectionComboBox")!;
            box.SelectedItem = box.Items.Cast<ComponentInfoWindow.CollectionChoice>().Single(choice => choice.IsNew);

            Assert.Equal("NTSC", Assert.Single(this.thisStore.OfBoard("Commodore 64", "250407")).Region);
        });
    }

    // The pick is the board's: every popup of it is told, so none shows a pick that is no longer where its captures go (code
    // review, 2026-11-27).
    [Fact]
    public void A_pick_is_told_to_the_other_popups()
    {
        var told = new List<string?>();

        UiTest.Run(() =>
        {
            var window = new ComponentInfoWindow();
            window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [], [], [], "PAL",
                Path.GetTempPath(), [], string.Empty, string.Empty);
            window.UseCollections(this.Context() with { CollectionChanged = told.Add });
            window.UpdateOscilloscopeSessionTitleState(true, true);

            var box = window.FindControl<ComboBox>("CollectionComboBox")!;
            box.SelectedItem = box.Items.Cast<ComponentInfoWindow.CollectionChoice>().Single(choice => choice.IsNew);

            // Told with no collection's content changed - an open collection window is left as it is (code review, 2026-11-27).
            Assert.Equal([(string?)null], told);
        });
    }

    // A collection deleted elsewhere is no pick: the drop-down falls back to "None".
    [Fact]
    public void A_collection_picked_and_since_deleted_is_no_longer_picked()
    {
        LocalCollection collection = this.thisStore.Create("Commodore 64", "250407", null, "Gone", DateTimeOffset.UtcNow)!;
        UserSettings.SetCollectionOfBoard(BoardKey, collection.LocalId);
        this.thisStore.Delete(collection.LocalId);

        UiTest.Run(() =>
        {
            ComponentInfoWindow window = this.Popup();

            Assert.Equal(ComponentInfoWindow.NoCollectionChoice, window.FindControl<ComboBox>("CollectionComboBox")!.SelectedItem?.ToString());
        });
    }
}
