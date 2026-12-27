using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// A deep capture in the component info window (ComponentInfoWindow.Replay.cs; owner request, 2026-12-08: "I want to clearly
// differentiate and see if the pin image I am viewing is a "Deep capture" or just a normal "Image". Also, when this is a deep capture,
// I think I want to see the virtual scope where the large image is"): a badge saying which it is, the recording replayed in the image's
// place - started paused - and the oscilloscope set as it is turned.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class ComponentInfoWindowReplayTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public ComponentInfoWindowReplayTests() =>
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));

    // An EMPTY file, never a missing one: LoadFrom keeps the settings in memory when there is no file.
    public void Dispose()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        this.thisWorkspace.Dispose();
    }

    // Pin 3's baseline an image, pin 12's a deep capture - its picture drawn from its recording.
    private static readonly ComponentImageEntry Image3 = new()
    {
        BoardLabel = "U8", Pin = "3", Name = "D0", File = "Scope baseline/U8_3_D0.png", TimeDiv = "50us", VoltsDiv = "2V", TriggerLevelVolts = "1V",
    };

    private static readonly ComponentImageEntry Deep12 = new()
    {
        BoardLabel = "U8", Pin = "12", Name = "/RAS", Recording = "Scope baseline/U8_12_RAS.crtrec", TimeDiv = "200us", VoltsDiv = "1V", TriggerLevelVolts = "1.5V",
    };

    // ###########################################################################################
    // A popup of U8 showing `images` - pin 3's shown first - the files under a data root of its own; with `recordingHere` false the
    // deep capture's recording is not on this computer, and with `screenHere` its screen is in the board's deep capture screens
    // (RecordingScreen), as every published deep capture's is.
    // ###########################################################################################
    private async Task<ComponentInfoWindow> PopupAsync(bool recordingHere = true, bool screenHere = false, params ComponentImageEntry[] alsoOnlyAsScreens)
    {
        string root = this.thisWorkspace.Path_("Data-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(root, "Scope baseline"));
        File.WriteAllBytes(Path.Combine(root, "Scope baseline", "U8_3_D0.png"), FakeBaselineScope.Png);
        ComponentImageEntry deep = Deep12;

        if (recordingHere)
        {
            File.WriteAllBytes(Path.Combine(root, "Scope baseline", "U8_12_RAS.crtrec"), this.thisRecordingBytes ?? CRT.Data.Tests.TestRecording.Of());
        }

        if (screenHere)
        {
            DeepTrace trace = RecordingTrace.Read(CRT.Data.Tests.TestRecording.Of(), out _)!;

            File.WriteAllBytes(
                Path.Combine(root, RecordingScreen.FileName.Replace('/', Path.DirectorySeparatorChar)),
                RecordingScreen.Write(alsoOnlyAsScreens.Prepend(Deep12).Select(row => RecordingScreens.Make(trace, row.Recording, row.ThumbnailView))));
            deep = Deep12.WithRecordingScreen(RecordingScreen.FileName);
        }

        var window = new ComponentInfoWindow();

        window.SetComponent(
            "U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }],
            [Image3, deep, .. alsoOnlyAsScreens.Select(row => row.WithRecordingScreen(RecordingScreen.FileName))],
            [], [], "PAL", root, [], string.Empty, string.Empty);
        window.Show();

        // The load to its end, however long a loaded machine takes to draw the deep capture's thumbnail - then its selection set.
        await window.ImagesLoadedForTests.WaitAsync(TimeSpan.FromSeconds(30));
        await Until(() => Thumbnails(window).SelectedItem is not null, "The baselines are never shown.");
        return window;
    }

    private static ListBox Thumbnails(ComponentInfoWindow window) => window.FindControl<ListBox>("ThumbnailList")!;

    private static ScopeReplayPanel Replay(ComponentInfoWindow window) => window.FindControl<ScopeReplayPanel>("InfoReplay")!;

    private static string KindShown(ComponentInfoWindow window) =>
        window.FindControl<Border>("InfoKindBorder")!.IsVisible ? window.FindControl<TextBlock>("InfoKindText")!.Text ?? string.Empty : string.Empty;

    private static bool IsVisible(ComponentInfoWindow window, string name) => window.FindControl<Control>(name)!.IsVisible;

    private static async Task Until(Func<bool> condition, string what)
    {
        for (int attempt = 0; attempt < 300 && !condition(); attempt++)
        {
            Dispatcher.UIThread.RunJobs();
            await Task.Delay(10);
        }

        Assert.True(condition(), what);
    }

    // Pin 12's deep capture shown, its replay in the image's place.
    private static async Task ShowDeepCaptureAsync(ComponentInfoWindow window)
    {
        Thumbnails(window).SelectedIndex = 1;
        await Until(() => window.IsReplayShownForTests, "The deep capture is never replayed.");
    }

    // ###########################################################################################
    // The image says it is one, and its settings stand over it as ever; the deep capture says it is one, is replayed where the image
    // stood - its T/DIV, V/DIV and trigger level on the replay's screen, so their badges go - and the image comes back with its badges.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_says_so_and_is_replayed_in_the_images_place()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();

            Assert.Equal(ComponentPopupContent.ImageKind, KindShown(window));
            Assert.Contains("ImageKind", window.FindControl<Border>("InfoKindBorder")!.Classes);
            Assert.False(window.IsReplayShownForTests);
            Assert.True(IsVisible(window, "MainImageContainer"));
            Assert.True(IsVisible(window, "InfoScopeTimeDivBorder"));

            await ShowDeepCaptureAsync(window);

            Assert.Equal(ComponentPopupContent.DeepCaptureKind, KindShown(window));
            Assert.Contains("DeepCapture", window.FindControl<Border>("InfoKindBorder")!.Classes);
            Assert.DoesNotContain("ImageKind", window.FindControl<Border>("InfoKindBorder")!.Classes);
            Assert.False(IsVisible(window, "MainImageContainer"));
            Assert.NotNull(Replay(window).Trace);
            Assert.False(IsVisible(window, "InfoScopeTimeDivBorder"));
            Assert.False(IsVisible(window, "InfoScopeVoltsDivBorder"));
            Assert.False(IsVisible(window, "InfoScopeTriggerBorder"));

            // It changes nothing of the board, and is shown in place only ("Show larger" went the same day it came - owner request).
            Assert.False(Replay(window).OffersThumbnail);
            Assert.Null(Replay(window).FindControl<Button>("ShowLargerButton"));

            Thumbnails(window).SelectedIndex = 0;
            await window.ReplayShownForTests;

            Assert.False(window.IsReplayShownForTests);
            Assert.Null(Replay(window).Trace);
            Assert.True(IsVisible(window, "MainImageContainer"));
            Assert.True(IsVisible(window, "InfoScopeTimeDivBorder"));
            Assert.Equal(ComponentPopupContent.ImageKind, KindShown(window));

            window.Close();
        });
    }

    // The recording's bytes PopupAsync writes - a good one's, unless a test says otherwise.
    private byte[]? thisRecordingBytes;

    // A deep capture whose recording IS here, but damaged, is no "not downloaded" one (code review loop, 2026-12-09: whether it was here
    // was taken from whether it could be drawn): it says it is a deep capture, and nothing is replayed of it.
    [Fact]
    public async Task A_damaged_recording_here_is_no_deep_capture_not_downloaded()
    {
        this.thisRecordingBytes = [.. CRT.Data.Tests.TestRecording.Of().Take(40)];

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();

            Thumbnails(window).SelectedIndex = 1;
            await window.ReplayShownForTests;
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(ComponentPopupContent.DeepCaptureKind, KindShown(window));
            Assert.False(window.IsReplayShownForTests);

            window.Close();
        });
    }

    // ###########################################################################################
    // A deep capture whose recording is not on this computer says so in its badge, "Deep capture - not downloaded" (owner request,
    // 2026-12-08: "it must be visuzlied also in the "Deep capture" badge, that this is without deep data") - and with no screen of it in
    // the board's deep capture screens either (a draft's, made at Submit) nothing is replayed.
    // ###########################################################################################
    [Fact]
    public async Task A_deep_capture_whose_recording_is_not_here_says_not_downloaded_and_is_not_replayed()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync(recordingHere: false);

            Thumbnails(window).SelectedIndex = 1;
            await window.ReplayShownForTests;
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(ComponentPopupContent.DeepCaptureNotDownloadedKind, KindShown(window));
            Assert.Contains("DeepCapture", window.FindControl<Border>("InfoKindBorder")!.Classes);
            Assert.False(window.IsReplayShownForTests);
            Assert.True(IsVisible(window, "MainImageContainer"));

            window.Close();
        });
    }

    // ###########################################################################################
    // ITS SCREEN IN THE BOARD'S DEEP CAPTURE SCREENS, ITS RECORDING NOT HERE: the screen shown in the image's place, LOCKED (owner request,
    // 2026-12-08: "it should not be possible to change T/DIV etc. in this case, as it does not have more data to show"; asked, "Locked
    // virtual scope") - no "Play", Up turns nothing, the wheel over it goes to another image, and the badge says the recording is not
    // downloaded.
    // ###########################################################################################
    [Fact]
    public async Task Its_screen_is_shown_locked_when_only_the_boards_screens_hold_it()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync(recordingHere: false, screenHere: true);

            Thumbnails(window).SelectedIndex = 1;
            await Until(() => window.IsReplayShownForTests, "The screen of the deep capture is never shown.");

            var screen = (VirtualScopeView)Replay(window).Screen;

            Assert.Equal(ComponentPopupContent.DeepCaptureNotDownloadedKind, KindShown(window));
            Assert.False(IsVisible(window, "MainImageContainer"));
            Assert.True(Replay(window).IsStill);
            Assert.True(screen.IsLocked);
            Assert.False(Replay(window).FindControl<Control>("ButtonsPanel")!.IsVisible);

            // Its settings are on it, as captured - 200us a division, the recording's own (TestRecording) - and nothing plays.
            Assert.Contains(screen.ControlValues, value => value.Contains("µs", StringComparison.Ordinal));
            Assert.Null(Replay(window).Trace);

            string[] before = [.. screen.ControlValues];
            Assert.False(Replay(window).TakeKey(Key.Up));
            window.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = Key.Up });
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(before, screen.ControlValues);

            // The wheel over it zooms nothing: it goes to the image before, which lets go of it.
            Wheel(window, screen, up: false);
            Assert.Equal(0, Thumbnails(window).SelectedIndex);
            await window.ReplayShownForTests;

            Assert.False(window.IsReplayShownForTests);
            Assert.False(Replay(window).IsStill);

            Thumbnails(window).SelectedIndex = 1;
            await Until(() => window.IsReplayShownForTests, "The screen of the deep capture is never shown again.");

            Assert.True(Replay(window).IsStill);

            window.Close();
        });
    }

    // ###########################################################################################
    // EVERY CAPTURE OF THE BOARD IS IN THE ONE FILE: going from one to another shows the other's screen - each found by its recording and
    // view - never the one shown before.
    // ###########################################################################################
    [Fact]
    public async Task Each_capture_in_the_boards_screens_shows_its_own()
    {
        await UiTest.RunAsync(async () =>
        {
            var deep13 = new ComponentImageEntry
            {
                BoardLabel = "U8", Pin = "13", Name = "/CAS", Recording = "Scope baseline/U8_13_CAS.crtrec",
                ThumbnailView = new RecordingView(5e-5, 1, 1.5, 0, 0).ToText(), TimeDiv = "50us", VoltsDiv = "1V", TriggerLevelVolts = "1.5V",
            };

            ComponentInfoWindow window = await this.PopupAsync(recordingHere: false, screenHere: true, deep13);

            bool Shows(string timeDiv) =>
                window.IsReplayShownForTests && ((VirtualScopeView)Replay(window).Screen).ControlValues.Any(value => value.Contains(timeDiv, StringComparison.Ordinal));

            Thumbnails(window).SelectedIndex = 1;
            await Until(() => Shows("200µs"), "The screen of pin 12's capture is never shown.");

            Thumbnails(window).SelectedIndex = 2;
            await Until(() => Shows("50µs"), "The screen of pin 13's capture is never shown - or pin 12's stays.");

            Assert.True(Replay(window).IsStill);

            Thumbnails(window).SelectedIndex = 1;
            await Until(() => Shows("200µs"), "Pin 12's screen is never shown again.");

            window.Close();
        });
    }

    // ###########################################################################################
    // A recording on this computer outweighs its screen in the board's file: replayed, never locked.
    // ###########################################################################################
    [Fact]
    public async Task A_recording_here_is_replayed_though_its_screen_is_in_the_boards_file_too()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync(recordingHere: true, screenHere: true);
            await ShowDeepCaptureAsync(window);

            Assert.Equal(ComponentPopupContent.DeepCaptureKind, KindShown(window));
            Assert.False(Replay(window).IsStill);
            Assert.True(Replay(window).FindControl<Control>("ButtonsPanel")!.IsVisible);

            window.Close();
        });
    }

    // ###########################################################################################
    // While it is replayed, Up and Down turn its trigger level - and Left is still the window's, to the image before.
    // ###########################################################################################
    [Fact]
    public async Task Up_turns_the_replay_and_Left_goes_to_the_image_before()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();
            await ShowDeepCaptureAsync(window);

            void Hit(Key key) => window.RaiseEvent(new KeyEventArgs { RoutedEvent = InputElement.KeyDownEvent, Key = key });

            double? before = Replay(window).View!.TriggerLevel;

            Hit(Key.Up);
            Dispatcher.UIThread.RunJobs();

            Assert.NotEqual(before, Replay(window).View!.TriggerLevel);
            Assert.Equal(1, Thumbnails(window).SelectedIndex);

            Hit(Key.Left);
            Dispatcher.UIThread.RunJobs();

            Assert.Equal(0, Thumbnails(window).SelectedIndex);
            Assert.False(window.IsReplayShownForTests);

            window.Close();
        });
    }

    // ###########################################################################################
    // It starts PAUSED on the trace its picture shows (owner request, 2026-12-08: "always start paused - then the user can either click
    // "Play" or with mouseclick in image, to play it"): "Play" plays it, and a click on its screen pauses it and plays it on.
    // ###########################################################################################
    [Fact]
    public async Task It_starts_paused_and_Play_or_a_click_on_the_screen_plays_it()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();
            await ShowDeepCaptureAsync(window);

            Button pause = Replay(window).FindControl<Button>("PauseButton")!;

            Assert.True(Replay(window).IsPaused);
            Assert.Equal("Play", pause.Content);

            pause.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Assert.False(Replay(window).IsPaused);
            Assert.Equal("Pause", pause.Content);

            ClickOnScreen(window);
            Assert.True(Replay(window).IsPaused);

            ClickOnScreen(window);
            Assert.False(Replay(window).IsPaused);

            // Another deep capture shown again starts paused again.
            Thumbnails(window).SelectedIndex = 0;
            await window.ReplayShownForTests;
            await ShowDeepCaptureAsync(window);
            Assert.True(Replay(window).IsPaused);

            window.Close();
        });
    }

    // A click - no drag - in the middle of the replay's screen, as the pointer does it: on what was drawn last.
    private static void ClickOnScreen(ComponentInfoWindow window)
    {
        Dispatcher.UIThread.RunJobs();
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();

        VirtualScopeView screen = Replay(window).FindControl<VirtualScopeView>("ScreenView")!;
        Point at = screen.TranslatePoint(screen.PlaceForTests(0), window)!.Value;

        window.MouseMove(at);
        window.MouseDown(at, MouseButton.Left);
        window.MouseUp(at, MouseButton.Left);
        Dispatcher.UIThread.RunJobs();
    }

    // ###########################################################################################
    // How it is replayed stands on a line of its own, as wide as the replay - never cut short beside what the mouse does (owner report,
    // 2026-12-08: "how can we improve here, so this text can be fully visible?").
    // ###########################################################################################
    [Fact]
    public async Task The_replays_line_has_the_replays_whole_width()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();
            await ShowDeepCaptureAsync(window);
            Dispatcher.UIThread.RunJobs();

            TextBlock line = Replay(window).FindControl<TextBlock>("LineText")!;

            Assert.False(string.IsNullOrEmpty(line.Text));
            Assert.Equal(Replay(window).Bounds.Width, line.Bounds.Width, 0);

            // And the screen keeps most of the room in a narrow popup: what the mouse does, wrapped word by word beside the buttons, took all
            // of its height there (2026-12-08) - it is two lines at most.
            Assert.True(Replay(window).FindControl<VirtualScopeView>("ScreenView")!.Bounds.Height > Replay(window).Bounds.Height / 2,
                $"The screen is {Replay(window).FindControl<VirtualScopeView>("ScreenView")!.Bounds.Height} of {Replay(window).Bounds.Height} high.");

            window.Close();
        });
    }

    // ###########################################################################################
    // THE OSCILLOSCOPE FOLLOWS THE REPLAY while "Synchronize oscilloscope" is checked (owner requests, 2026-12-08: "when I change a
    // setting on the virtual scope, I want it to sync that change to my oscilloscope also", "only do sync the oscilloscope, for the
    // "advanced deep capture" stuff, if it has passed the deep capture test", "for the simple SCPI commands, then it should be synced -
    // like T/DIV etc."): only what was turned, the trigger level and the V/DIV always - the 0V position with the V/DIV only where "Test
    // deep capture" has passed (a DeepCapture offered). Nothing as the replay starts.
    // ###########################################################################################
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task What_is_turned_in_the_replay_is_set_on_the_oscilloscope(bool deepCaptureTested)
    {
        var scope = new FakeBaselineScope { DeepCapture = deepCaptureTested ? SimulatedRigol.Ds2202A : null };

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.SyncedPopupAsync(scope, synchronized: true);
            await ShowDeepCaptureAsync(window);

            Assert.Empty(scope.Applied);
            Assert.Empty(scope.ZeroSet);

            // Up: the trigger level a step up, 1.5 V to 1.6 V - that alone.
            Assert.True(Replay(window).TakeKey(Key.Up));
            await window.ScopeSyncingForTests;

            ComponentImageEntry level = Assert.Single(scope.Applied);
            Assert.Equal("1.6V", level.TriggerLevelVolts);
            Assert.Equal(string.Empty, level.TimeDiv);
            Assert.Equal(string.Empty, level.VoltsDiv);
            Assert.Equal("12", level.Pin);
            Assert.Empty(scope.ZeroSet);
            Assert.Empty(scope.TriggersSet);

            // 2 V a division from 1 V: the V/DIV - and where it is tested, 0 V where the trace keeps it, -4 V.
            Assert.True(Replay(window).TakeKey(Key.NumPad2));
            await window.ScopeSyncingForTests;

            Assert.Equal(2, scope.Applied.Count);
            Assert.Equal("2V", scope.Applied[1].VoltsDiv);
            Assert.Equal(string.Empty, scope.Applied[1].TriggerLevelVolts);

            if (deepCaptureTested)
            {
                Assert.Equal([-4.0], scope.ZeroSet);
            }
            else
            {
                Assert.Empty(scope.ZeroSet);
            }

            window.Close();
        });
    }

    // Not synchronized, nothing is sent - and checked again, only what is turned from then on.
    [Fact]
    public async Task Not_synchronized_nothing_of_the_replay_is_sent()
    {
        var scope = new FakeBaselineScope();

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.SyncedPopupAsync(scope, synchronized: false);
            await ShowDeepCaptureAsync(window);

            Assert.True(Replay(window).TakeKey(Key.NumPad2));
            await window.ScopeSyncingForTests;
            Assert.Empty(scope.Applied);

            window.FindControl<CheckBox>("SyncOscilloscopeCheckBox")!.IsChecked = true;
            Assert.True(Replay(window).TakeKey(Key.Up));
            await window.ScopeSyncingForTests;

            ComponentImageEntry sent = Assert.Single(scope.Applied);
            Assert.Equal("1.6V", sent.TriggerLevelVolts);
            Assert.Equal(string.Empty, sent.VoltsDiv);

            window.Close();
        });
    }

    // ###########################################################################################
    // THE WHEEL GOES TO ANOTHER IMAGE ANYWHERE IN THE LEFT PANEL BUT ON THE IMAGE ITSELF OR A DEEP CAPTURE'S SCREEN (owner request,
    // 2026-12-08: "make the mousewheel scroll thumbnails, whenever the mouse cursor is not hovering the exact image or deep scan (only in
    // the left-side panel)"): beside the image it goes to the next, on the replay's screen it zooms the replay, on the replay's buttons it
    // goes back, and on the image "Mousewheel will zoom image" zooms it - off, there too it goes to another image.
    // ###########################################################################################
    [Fact]
    public async Task The_wheel_zooms_only_on_the_image_or_the_replays_screen_and_elsewhere_goes_to_another_image()
    {
        UserSettings.ComponentInfoScrollAction = "Image zoom";

        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync();
            Border area = window.FindControl<Border>("MainImageClickArea")!;
            Border image = window.FindControl<Border>("MainImageContainer")!;

            // The 1 x 1 picture fits the area's height, centred - the room at its left is no image.
            Dispatcher.UIThread.RunJobs();
            Assert.True(image.Bounds.Left > 4, $"The image fills its area ({image.Bounds} of {area.Bounds}).");

            Wheel(window, area, new Point(2, area.Bounds.Height / 2), up: true);
            await Until(() => window.IsReplayShownForTests, "The wheel beside the image goes to no other image.");
            Assert.Equal(1, Thumbnails(window).SelectedIndex);

            // On the replay's screen it zooms the replay, and stays on its image.
            double before = Replay(window).View!.SecondsPerDivision;
            Wheel(window, Replay(window).Screen, up: true);
            Assert.NotEqual(before, Replay(window).View!.SecondsPerDivision);
            Assert.Equal(1, Thumbnails(window).SelectedIndex);

            // On its buttons it goes to the image before.
            Button pause = Replay(window).FindControl<Button>("PauseButton")!;
            Wheel(window, pause, up: false);
            Assert.Equal(0, Thumbnails(window).SelectedIndex);
            await window.ReplayShownForTests;

            // On the image it zooms it, and stays on it.
            Wheel(window, image, up: true);
            Assert.True(((MatrixTransform)image.RenderTransform!).Matrix.M11 > 1);
            Assert.Equal(0, Thumbnails(window).SelectedIndex);

            // "Mousewheel will zoom image" unchecked, on the image too it goes to the next.
            window.FindControl<CheckBox>("MousewheelZoomCheckBox")!.IsChecked = false;
            Wheel(window, image, up: true);
            Assert.Equal(1, Thumbnails(window).SelectedIndex);

            window.Close();
        });
    }

    private static Point Centre(Control control) => new(control.Bounds.Width / 2, control.Bounds.Height / 2);

    // A turn of the wheel on the middle of `control` - read once it is laid out: the replay's screen, just shown, may have no size yet
    // (the flake hunt, 2026-12-11: read before, under load the wheel missed the screen and nothing was zoomed).
    private static void Wheel(ComponentInfoWindow window, Control control, bool up) => Wheel(window, control, null, up);

    // A turn of the wheel at `at` on `control` - its middle with none - as the pointer does it: on what was drawn last.
    private static void Wheel(ComponentInfoWindow window, Control control, Point? at, bool up)
    {
        Dispatcher.UIThread.RunJobs();
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();

        Point inWindow = control.TranslatePoint(at ?? Centre(control), window)!.Value;
        window.MouseMove(inWindow);
        window.MouseWheel(inWindow, new Vector(0, up ? 1 : -1));
        Dispatcher.UIThread.RunJobs();
    }

    // A popup as PopupAsync's, with an oscilloscope session and the replay's oscilloscope `scope`, "Synchronize oscilloscope" as said.
    private async Task<ComponentInfoWindow> SyncedPopupAsync(FakeBaselineScope scope, bool synchronized)
    {
        UserSettings.EnableNetworkConnectedOscilloscopeTab = true;
        UserSettings.ComponentInfoOscilloscopeSyncEnabled = synchronized;

        ComponentInfoWindow window = await this.PopupAsync();

        window.ReplayScopeForTests = scope;
        window.UpdateOscilloscopeSessionTitleState(true, true);
        return window;
    }
}
