using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;
using Handlers.Theming;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "CAPTURE NEW BASELINE FOR PIN [12]" ON THE COMPONENT INFO WINDOW (ComponentInfoWindow.CaptureButtons.cs; owner requests, 2026-12-06: "I do
// want the possibility to capture both a new baseline and I want to be able to capture also a baseline into the web collection ... There
// must be a button for it, so it is possible to know what to do", and 2026-12-08: "Rename "Capture new baseline" to "Capture new baseline
// for pin [15]" ... disabled if the image is not a pin", the virtual oscilloscope "its own individual window ... when I close the virtual
// oscilloscope, then it returns to the same places as from where it was called"): beside "Edit component" and offered with it, while the
// "Oscilloscope" tab is turned on, pressable while it has a session and a baseline is shown - and pressed, the popup STAYS and hands over
// the baseline shown and itself. "Capture into collection" is ComponentInfoWindowCollectionsTests', where the collections are.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class ComponentInfoWindowCaptureButtonsTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public ComponentInfoWindowCaptureButtonsTests()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        UserSettings.EnableNetworkConnectedOscilloscopeTab = true;
    }

    // An EMPTY file, never a missing one: LoadFrom keeps the settings in memory when there is no file.
    public void Dispose()
    {
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile(Guid.NewGuid().ToString("N") + ".json", "{}"));
        this.thisWorkspace.Dispose();
    }

    private static readonly ComponentImageEntry Pin12 = new() { BoardLabel = "U8", Pin = "12", Name = "/RAS", File = "Scope baseline/U8_12_RAS.png" };

    private static readonly ComponentImageEntry Pin12Again = new() { BoardLabel = "U8", Pin = "12", Name = "/RAS", File = "Scope baseline/U8_12_RAS_2.png" };

    private static readonly ComponentImageEntry Pin3 = new() { BoardLabel = "U8", Pin = "3", Name = "D0", File = "Scope baseline/U8_3_D0.png" };

    private static readonly ComponentImageEntry Picture = new() { BoardLabel = "U8", Name = "Top", File = "Component images/U8_top.png" };

    private static Button Button(ComponentInfoWindow window) => window.FindControl<Button>("CaptureBaselineButton")!;

    private static string Label(ComponentInfoWindow window) => BoldRuns.TextOf(window.FindControl<TextBlock>("CaptureBaselineText")!);

    private static ListBox Thumbnails(ComponentInfoWindow window) => window.FindControl<ListBox>("ThumbnailList")!;

    // The data folder of the last popup made.
    private string thisRoot = string.Empty;

    // The component set again on `window` with `images`, from the last popup's data folder - waited for until its images are read anew.
    private async Task SetAgainAsync(ComponentInfoWindow window, List<ComponentImageEntry> images)
    {
        ListBox thumbnails = Thumbnails(window);
        object? before = thumbnails.ItemsSource;

        window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], images, [], [], "PAL", this.thisRoot, [], string.Empty, string.Empty);

        for (int attempt = 0; attempt < 300 && (ReferenceEquals(thumbnails.ItemsSource, before) || thumbnails.SelectedItem is null); attempt++)
        {
            Dispatcher.UIThread.RunJobs();
            await Task.Delay(10);
        }

        Assert.False(ReferenceEquals(thumbnails.ItemsSource, before), "The images are never read anew.");
    }

    // A popup of U8 showing `images`, read from a data folder of its own, its oscilloscope session seen and active when `session`.
    private async Task<ComponentInfoWindow> PopupAsync(IReadOnlyList<ComponentImageEntry> images, bool session)
    {
        string root = this.thisWorkspace.Path_("Data-" + Guid.NewGuid().ToString("N"));
        this.thisRoot = root;

        foreach (ComponentImageEntry image in images)
        {
            string path = Path.Combine(root, image.File.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(
                path,
                Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="));
        }

        var window = new ComponentInfoWindow();

        window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [.. images], [], [], "PAL", root, [], string.Empty, string.Empty);
        window.UpdateOscilloscopeSessionTitleState(true, session);

        await ShownAsync(window, images.Count > 0 ? 0 : -1);
        return window;
    }

    // Waits for the images to be read and the one at `index` selected (-1: none at all).
    private static async Task ShownAsync(ComponentInfoWindow window, int index)
    {
        ListBox thumbnails = Thumbnails(window);

        for (int attempt = 0; attempt < 300 && index >= 0 && thumbnails.SelectedIndex != index; attempt++)
        {
            Dispatcher.UIThread.RunJobs();
            await Task.Delay(10);
        }

        Assert.True(index < 0 || thumbnails.SelectedIndex == index, $"Image {index} is never shown.");
    }

    // ###########################################################################################
    // Offered where "Edit component" is - the board shown, never on the Contribute tab's own preview, which offers neither - while the
    // "Oscilloscope" tab is turned on; greyed out until the oscilloscope is connected AND a baseline is shown, the tooltip saying why.
    // ###########################################################################################
    [Fact]
    public async Task Capture_new_baseline_is_offered_with_Edit_component_while_the_Oscilloscope_tab_is_on()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([], session: false);
            Button capture = Button(window);

            // The Contribute tab's preview: neither offered.
            window.OfferEdit(null, string.Empty);
            window.OfferBaselineCapture(null);
            Assert.False(capture.IsVisible);

            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((_, _, _) => { });
            Assert.True(capture.IsVisible);
            Assert.False(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsScopeTip, ToolTip.GetTip(capture));

            // No baseline shown: no pin to name, and nothing to capture.
            window.UpdateOscilloscopeSessionTitleState(true, true);
            Assert.False(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsPinTip, ToolTip.GetTip(capture));
            Assert.Equal("Capture new baseline", Label(window));

            // Another board shown: not this board's component, as "Edit component" is not.
            window.FollowBoardShown("Commodore/C64/250425/board.json");
            Assert.False(capture.IsVisible);
            window.FollowBoardShown(string.Empty);
            Assert.True(capture.IsVisible);

            // The "Oscilloscope" tab turned off: nothing of an oscilloscope offered.
            UserSettings.EnableNetworkConnectedOscilloscopeTab = false;
            window.UpdateOscilloscopeSessionTitleState(true, true);
            Assert.False(capture.IsVisible);
        });
    }

    // ###########################################################################################
    // Its label names the pin of the baseline shown, bold; a picture of no pin greys it out - and "Collect captures into" with it, its
    // label, drop-down and buttons (owner request, 2026-12-08).
    // ###########################################################################################
    [Fact]
    public async Task The_button_names_the_pin_shown_and_a_picture_of_no_pin_greys_out_both_ways_to_capture()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12, Picture], session: true);
            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((_, _, _) => { });

            Button capture = Button(window);
            Grid collectionRow = window.FindControl<Grid>("CollectionRowGrid")!;

            Assert.Equal("Capture new baseline for pin [12]", Label(window));
            Assert.Contains(
                window.FindControl<TextBlock>("CaptureBaselineText")!.Inlines!.OfType<Avalonia.Controls.Documents.Run>(),
                run => run.Text == "12" && run.FontWeight == Avalonia.Media.FontWeight.Bold);
            Assert.True(capture.IsEnabled);
            Assert.True(collectionRow.IsEnabled);

            Thumbnails(window).SelectedIndex = 1;
            Dispatcher.UIThread.RunJobs();

            Assert.Equal("Capture new baseline", Label(window));
            Assert.False(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsPinTip, ToolTip.GetTip(capture));
            Assert.False(collectionRow.IsEnabled);
        });
    }

    // ###########################################################################################
    // GREYED OUT IS SEEN (owner report, 2026-12-12: "when I do NOT view a specific pin, then I want the "Capture new baseline" button
    // disabled - it should only be enabled when it is actually possible to do this"). It WAS disabled off a pin, and looked as pressable as
    // "Edit component" beside it: its words - a TextBlock of their own, for the bold pin - were bound to "$parent[ContentPresenter]", and
    // $parent walks the LOGICAL tree, where the words' parent is the button; the binding never held, and App.axaml's style for every
    // TextBlock painted them in the window's text color whatever the button's state. They take the template presenter's color, which
    // Fluent greys out with the button - on a shown window, where the styles are applied.
    // ###########################################################################################
    [Fact]
    public async Task The_words_of_Capture_new_baseline_grey_out_with_the_button()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12, Picture], session: true);
            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((_, _, _) => { });
            window.Show();
            Dispatcher.UIThread.RunJobs();

            Button capture = Button(window);
            TextBlock words = window.FindControl<TextBlock>("CaptureBaselineText")!;
            Avalonia.Controls.Presenters.ContentPresenter presenter = Avalonia.VisualTree.VisualExtensions.GetVisualDescendants(capture)
                .OfType<Avalonia.Controls.Presenters.ContentPresenter>()
                .Single(part => part.Name == "PART_ContentPresenter");

            Assert.True(capture.IsEnabled);
            Assert.Same(presenter.Foreground, words.Foreground);
            var enabledColor = presenter.Foreground;

            // A picture of no pin: greyed out - and its words with it.
            Thumbnails(window).SelectedIndex = 1;
            Dispatcher.UIThread.RunJobs();

            Assert.False(capture.IsEnabled);
            Assert.NotSame(enabledColor, presenter.Foreground);
            Assert.Same(presenter.Foreground, words.Foreground);

            window.Close();
        });
    }

    // ###########################################################################################
    // A COMPONENT WITH NO IMAGE SHOWN AFTER ONE ON A PIN GREYS BOTH WAYS OUT (owner report, 2026-12-12, above).
    // ###########################################################################################
    [Fact]
    public async Task A_component_with_no_image_shown_after_one_on_a_pin_greys_out_both_ways_to_capture()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12], session: true);
            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((_, _, _) => { });

            Button capture = Button(window);
            Grid collectionRow = window.FindControl<Grid>("CollectionRowGrid")!;
            Assert.True(capture.IsEnabled);

            window.SetComponent("U9", "U9", [new ComponentEntry { BoardLabel = "U9", Category = "IC" }], [], [], [], "PAL", this.thisRoot, [], string.Empty, string.Empty);

            for (int attempt = 0; attempt < 100 && Thumbnails(window).ItemsSource is not null; attempt++)
            {
                Dispatcher.UIThread.RunJobs();
                await Task.Delay(10);
            }

            Dispatcher.UIThread.RunJobs();

            Assert.Null(Thumbnails(window).ItemsSource);
            Assert.Equal("Capture new baseline", Label(window));
            Assert.False(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsPinTip, ToolTip.GetTip(capture));
            Assert.False(collectionRow.IsEnabled);
        });
    }

    // ###########################################################################################
    // THE TITLE KEEPS ITS ROOM: THE BUTTONS BESIDE IT, OR UNDER IT WHERE THEY WOULD TAKE IT (owner report, 2026-12-10, CRT's first launch
    // on a Mac: "U28 | Bilateral switch | 4066" stood one letter a line). The title had only what the buttons left, and at the popup's
    // first size - 680 wide, halved - "Capture new baseline" and "Edit component" left it some 15 px; a popup made wider, as on Windows,
    // hid it. Each width here is also twice a real one, as the headless font is twice as wide: 1360 is the first size as a real font
    // fills it, where the two buttons must stand whole in the row under the title, and wide they stay beside it.
    // ###########################################################################################
    [Theory]
    [InlineData(680, false, false)]
    [InlineData(1360, true, false)]
    [InlineData(2400, true, true)]
    public async Task The_title_keeps_its_room_with_the_buttons_beside_it_or_under_it(double width, bool buttonsWhole, bool beside)
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12], session: true);
            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((_, _, _) => { });
            window.Width = width;
            window.Show();

            for (int pass = 0; pass < 3; pass++)
            {
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
            }

            SelectableTextBlock title = window.FindControl<SelectableTextBlock>("TitleText")!;
            Control row = Assert.IsAssignableFrom<Control>(title.Parent);
            Button[] buttons = [Button(window), window.FindControl<Button>("EditComponentButton")!];

            Assert.True(
                title.Bounds.Width >= ComponentInfoWindow.TitleKeepsAtLeast,
                $"The title has {title.Bounds.Width:F0} px of a row {row.Bounds.Width:F0} px wide");

            foreach (Button button in buttons)
            {
                Assert.True(button.IsVisible);
                Point topLeft = button.TranslatePoint(default, row)!.Value;

                if (buttonsWhole)
                {
                    Assert.True(
                        topLeft.X >= -0.5 && topLeft.X + button.Bounds.Width <= row.Bounds.Width + 0.5,
                        $"A button {button.Bounds.Width:F0} px wide stands at {topLeft.X:F0} in a row {row.Bounds.Width:F0} px wide");
                }

                Assert.Equal(beside, topLeft.Y < title.Bounds.Bottom);
            }

            window.Close();
        });
    }

    // Pressed, the popup STAYS - the virtual oscilloscope opens over it - and hands over the component's label, the baseline shown and itself.
    [Fact]
    public async Task Capture_new_baseline_keeps_the_popup_and_hands_over_the_baseline_shown()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12], session: true);
            (string Label, ComponentImageEntry Baseline, ComponentInfoWindow Popup)? asked = null;

            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((label, baseline, popup) => asked = (label, baseline, popup));
            window.Show();

            Button capture = Button(window);
            Assert.True(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureBaselineOnPinTip, ToolTip.GetTip(capture));

            capture.RaiseEvent(new RoutedEventArgs(Avalonia.Controls.Button.ClickEvent));
            Dispatcher.UIThread.RunJobs();

            Assert.True(window.IsVisible);
            Assert.Equal("U8", asked?.Label);
            Assert.Equal(("12", "Scope baseline/U8_12_RAS.png"), (asked?.Baseline.Pin, asked?.Baseline.File));
            Assert.Same(window, asked?.Popup);

            window.Close();
        });
    }

    // ###########################################################################################
    // SET ANEW, THE SAME IMAGE OF THE PIN (Main.ShowCapturedInPopupAsync): the image shown is a place - its pin and which of that pin's
    // images it is - and the component set again with that place asked for shows it, though other images stand before it; asked for
    // once only, as the next component set starts at its first image again.
    // ###########################################################################################
    [Fact]
    public async Task The_component_set_anew_shows_the_same_image_of_the_pin()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin3, Pin12, Pin12Again], session: true);
            ListBox thumbnails = Thumbnails(window);

            thumbnails.SelectedIndex = 2;
            Dispatcher.UIThread.RunJobs();
            Assert.Equal(("12", 1), window.ImagePlaceShown);

            window.ShowImagePlaceNext(window.ImagePlaceShown);
            await this.SetAgainAsync(window, [Pin3, Pin12, Pin12Again]);
            Assert.Equal(2, thumbnails.SelectedIndex);

            // Once only.
            await this.SetAgainAsync(window, [Pin3, Pin12, Pin12Again]);
            Assert.Equal(0, thumbnails.SelectedIndex);
            Assert.Equal(("3", 0), window.ImagePlaceShown);
        });
    }
}
