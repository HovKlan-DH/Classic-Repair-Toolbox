using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Threading;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// "CAPTURE NEW BASELINE" ON THE COMPONENT INFO WINDOW (ComponentInfoWindow.CaptureButtons.cs; owner request, 2026-12-06: "I do want the
// possibility to capture both a new baseline and I want to be able to capture also a baseline into the web collection ... There must be
// a button for it, so it is possible to know what to do"): beside "Edit component" and offered with it, while the "Oscilloscope" tab is
// turned on, pressable while it has a session - and pressed, the popup goes and the baseline shown is handed over. "Capture into
// collection" is ComponentInfoWindowCollectionsTests', where the collections are.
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

    private static Button Button(ComponentInfoWindow window) => window.FindControl<Button>("CaptureBaselineButton")!;

    // A popup of U8 showing `images`, read from a data folder of its own, its oscilloscope session seen and active when `session`.
    private async Task<ComponentInfoWindow> PopupAsync(IReadOnlyList<ComponentImageEntry> images, bool session)
    {
        string root = this.thisWorkspace.Path_("Data-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path.Combine(root, "Scope baseline"));
        File.WriteAllBytes(
            Path.Combine(root, "Scope baseline", "U8_12_RAS.png"),
            Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="));

        var window = new ComponentInfoWindow();

        window.SetComponent("U8", "U8", [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], [.. images], [], [], "PAL", root, [], string.Empty, string.Empty);
        window.UpdateOscilloscopeSessionTitleState(true, session);

        ListBox thumbnails = window.FindControl<ListBox>("ThumbnailList")!;

        for (int attempt = 0; attempt < 300 && images.Count > 0 && thumbnails.SelectedItem is null; attempt++)
        {
            Dispatcher.UIThread.RunJobs();
            await Task.Delay(10);
        }

        Assert.True(images.Count == 0 || thumbnails.SelectedItem is not null, "The baseline is never shown.");
        return window;
    }

    // ###########################################################################################
    // Offered where "Edit component" is - the board shown, never on the Contribute tab's own preview, which offers neither - while the
    // "Oscilloscope" tab is turned on; greyed out until the oscilloscope is connected, the tooltip saying why, then saying what it does.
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
            window.OfferBaselineCapture((_, _) => { });
            Assert.True(capture.IsVisible);
            Assert.False(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureNeedsScopeTip, ToolTip.GetTip(capture));

            window.UpdateOscilloscopeSessionTitleState(true, true);
            Assert.True(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureBaselineTip, ToolTip.GetTip(capture));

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

    // Pressed, the popup goes - it stands over CRT's window - and the baseline shown goes with the component's label.
    [Fact]
    public async Task Capture_new_baseline_closes_the_popup_and_hands_over_the_baseline_shown()
    {
        await UiTest.RunAsync(async () =>
        {
            ComponentInfoWindow window = await this.PopupAsync([Pin12], session: true);
            (string Label, ComponentImageEntry? Baseline)? asked = null;

            window.OfferEdit(_ => { }, string.Empty);
            window.OfferBaselineCapture((label, baseline) => asked = (label, baseline));
            window.Show();

            Button capture = Button(window);
            Assert.True(capture.IsEnabled);
            Assert.Equal(ComponentInfoWindow.CaptureBaselineOnPinTip, ToolTip.GetTip(capture));

            capture.RaiseEvent(new RoutedEventArgs(Avalonia.Controls.Button.ClickEvent));
            Dispatcher.UIThread.RunJobs();

            Assert.False(window.IsVisible);
            Assert.Equal("U8", asked?.Label);
            Assert.Equal(("12", "Scope baseline/U8_12_RAS.png"), (asked?.Baseline?.Pin, asked?.Baseline?.File));
        });
    }
}
