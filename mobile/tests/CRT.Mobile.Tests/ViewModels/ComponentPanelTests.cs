using System.Text.Json;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class ComponentPanelTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly RecordingNavigator navigator = new();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    private ComponentPanel PanelOf(string label, string boardId = "Commodore/C64/250407")
    {
        BoardFile board = Fixtures.Board();
        board.BoardId = boardId;
        return new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, label);
    }

    [Fact]
    public void The_panel_shows_everything_the_board_says_of_the_component_in_the_region()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        Assert.Equal("U7 | CPU | 6510", panel.Title);
        Assert.Equal("IC | 906100 | DIP-40", panel.CategoryLine);
        Assert.Equal("The processor.", panel.Description);
        Assert.Equal(["PAL", "NTSC"], panel.Regions.Select(r => r.Name));
        Assert.Equal(["PAL"], panel.Regions.Where(r => r.IsChosen).Select(r => r.Name));

        Assert.Equal(["Pinout", "Pin 2 - A0", "Pin 40 - RES"], panel.Gallery.Select(p => p.Name));
        Assert.Equal("Pictures and oscilloscope baselines", panel.GalleryHeading);
        Assert.Equal("Pins and oscilloscope baselines", panel.PinsHeading);
        Assert.Equal(
            ["1 VCC Power  -", "2 A0 Output Pulsing baseline", "10 A9 Output  -", "40 RES  HIGH baseline"],
            panel.Pins.Select(p => $"{p.Pin} {p.Name} {p.Direction} {p.Reading} {(p.HasImage ? "baseline" : "-")}"));
        Assert.Equal(["How the baselines were measured"], panel.MeasuringNotes.Select(n => n.Name));

        Assert.Equal("8500 - Drop-in replacement: The HMOS version.", string.Join("", panel.Replacements.Select(r => $"{r.Title}: {r.Note}")));
        Assert.Equal(["6510 datasheet PDF"], panel.Files.Select(f => $"{f.Name} {f.Kind}"));
        Assert.Equal(["6510 on Wikipedia en.wikipedia.org", "Call the shop Not a web address"], panel.Links.Select(l => $"{l.Name} {l.Where}"));
        Assert.False(panel.HasNoDetails);
    }

    [Fact]
    public void Another_region_shows_its_own_rows_and_is_where_the_next_panel_opens()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        panel.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);

        Assert.Equal("NTSC", panel.Region);
        Assert.Equal(["1", "2", "10"], panel.Pins.Select(p => p.Pin));
        Assert.Equal("NTSC", this.settings.RegionFor("Commodore/C64/250407"));

        using ComponentPanel next = this.PanelOf("U19");
        Assert.Equal("U19 | Video chip | 6567", next.Title);
    }

    // Kept in the settings file at once - iOS may end a suspended app without a word.
    [Fact]
    public void The_region_chosen_is_still_chosen_when_the_app_starts_again()
    {
        string path = Path.Combine(this.cache.Path, "settings.json");
        BoardFile board = Fixtures.Board();
        using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, PhoneSettings.Load(path), board, Fixtures.BoardTitle, "U7");

        panel.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);

        Assert.Equal("NTSC", PhoneSettings.Load(path).RegionFor(board.BoardId));
    }

    // Each board keeps its own (owner request, 2026-12-11); a board never set opens in the
    // region chosen last on any.
    [Fact]
    public void Each_board_opens_in_the_region_last_chosen_on_it()
    {
        using (ComponentPanel first = this.PanelOf("U7", boardId: "A"))
            first.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);

        using (ComponentPanel second = this.PanelOf("U7", boardId: "B"))
        {
            Assert.Equal("NTSC", second.Region);
            second.Regions.Single(r => r.Name == "PAL").ChooseCommand.Execute(null);
        }

        using ComponentPanel onA = this.PanelOf("U19", boardId: "A");
        using ComponentPanel onB = this.PanelOf("U19", boardId: "B");
        Assert.Equal(("NTSC", "PAL"), (onA.Region, onB.Region));
    }

    // "it should be clear that the user can select a pin and then see the oscilloscope base for
    // it" (owner request, 2026-12-11): said at the top of the panel, counted in the region shown.
    [Fact]
    public void The_panel_says_how_many_pins_open_a_baseline()
    {
        using ComponentPanel panel = this.PanelOf("U7");
        Assert.Equal("Oscilloscope baselines for 2 pins", panel.BaselineSummary);

        panel.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);
        Assert.Equal("Oscilloscope baseline for 1 pin", panel.BaselineSummary);

        using ComponentPanel none = this.PanelOf("U19");
        Assert.Equal(string.Empty, none.BaselineSummary);
    }

    [Fact]
    public void A_pin_with_a_baseline_opens_the_components_images_at_its_baseline()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        panel.Pins.Single(p => p.Pin == "40").OpenCommand.Execute(null);

        ImageViewerViewModel viewer = Assert.IsType<ImageViewerViewModel>(Assert.Single(this.navigator.Pages));
        Assert.Equal("U7 | CPU | 6510", viewer.Title);
        Assert.Equal(Fixtures.BoardTitle, viewer.Subtitle);
        Assert.Equal("3 of 3", viewer.Counter);
        Assert.Equal("Pin 40 - RES", viewer.Heading);
        Assert.False(panel.Pins.Single(p => p.Pin == "1").OpenCommand.CanExecute(null));
    }

    // "the baselines after the Pictures also, so they are also visible in that same strip" (owner
    // request, 2026-12-11): each opens the image viewer at itself, in the viewer's order.
    [Fact]
    public void A_picture_or_baseline_in_the_strip_opens_the_image_viewer_at_itself()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        panel.Gallery.Single(p => p.Name == "Pin 40 - RES").OpenCommand.Execute(null);
        panel.Gallery.Single(p => p.Name == "Pinout").OpenCommand.Execute(null);

        Assert.Equal(
            ["3 of 3 Pin 40 - RES", "1 of 3 Pinout"],
            this.navigator.Pages.Cast<ImageViewerViewModel>().Select(viewer => $"{viewer.Counter} {viewer.Heading}"));
    }

    [Fact]
    public void The_strips_heading_names_what_it_holds()
    {
        BoardFile board = Fixtures.Board();
        board.ComponentImages.Clear();
        using var baselinesOnly = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.Equal("Oscilloscope baselines", baselinesOnly.GalleryHeading);

        board = Fixtures.Board();
        board.ScopeBaselines.Clear();
        using var picturesOnly = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.Equal("Pictures", picturesOnly.GalleryHeading);
    }

    // A chip can have 64 baselines, about 3 MB: the thumbnails past what the strip shows load only
    // once it is scrolled near them.
    [Fact]
    public async Task Thumbnails_load_only_as_far_as_the_strip_is_wanted()
    {
        BoardFile board = Fixtures.Board();

        for (int pin = 100; pin < 110; pin++)
            board.ScopeBaselines.Add(new ComponentImageRow { BoardLabel = "U7", Region = "PAL", Pin = $"{pin}", Name = "More", File = "Scope baseline/U7_2_PAL.png" });

        using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.Equal(13, panel.Gallery.Count);

        await ComponentPanelTests.Until(() => panel.Gallery.Take(ComponentPanel.FirstThumbnails).All(p => !p.IsLoading));
        await Task.Delay(200, TestContext.Current.CancellationToken);
        Assert.All(panel.Gallery.Skip(ComponentPanel.FirstThumbnails), p => Assert.True(p.IsLoading, $"{p.Name} loaded before it was wanted"));

        panel.WantThumbnails(9);
        await ComponentPanelTests.Until(() => panel.Gallery.Take(9).All(p => !p.IsLoading));
        await Task.Delay(200, TestContext.Current.CancellationToken);
        Assert.All(panel.Gallery.Skip(9), p => Assert.True(p.IsLoading, $"{p.Name} loaded before it was wanted"));

        // Fewer than before changes nothing; the rest, wanted, all load.
        panel.WantThumbnails(2);
        panel.WantThumbnails(panel.Gallery.Count);
        await ComponentPanelTests.Until(() => panel.Gallery.All(p => !p.IsLoading));
    }

    private static async Task Until(Func<bool> done)
    {
        for (int tries = 0; tries < 500 && !done(); tries++)
            await Task.Delay(10, TestContext.Current.CancellationToken);

        Assert.True(done(), "It did not happen within five seconds.");
    }

    [Fact]
    public async Task A_file_downloads_and_then_opens_in_the_phones_viewer_under_its_name()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        await panel.Files[0].OpenCommand.ExecuteAsync(null);

        (string path, string title) = Assert.Single(this.navigator.Files);
        Assert.Equal("6510 datasheet", title);
        Assert.Equal(".pdf", Path.GetExtension(path));
        Assert.Equal(Fixtures.ImageBytes, await File.ReadAllBytesAsync(path));
        Assert.False(panel.Files[0].IsOpening);
    }

    [Fact]
    public async Task A_file_that_cannot_be_downloaded_says_why_and_opens_nothing()
    {
        using ComponentPanel panel = this.PanelOf("U7");
        this.server.Offline = true;

        await panel.Files[0].OpenCommand.ExecuteAsync(null);

        Assert.Empty(this.navigator.Files);
        Assert.Contains("Could not reach", panel.Files[0].Problem);
    }

    [Fact]
    public async Task Only_a_web_address_opens()
    {
        using ComponentPanel panel = this.PanelOf("U7");

        await panel.Links[0].OpenCommand.ExecuteAsync(null);

        Assert.Equal([new Uri("https://en.wikipedia.org/wiki/MOS_Technology_6510")], this.navigator.Links);
        Assert.False(panel.Links[1].OpenCommand.CanExecute(null));
        Assert.Null(LinkItem.WebAddressOf("javascript:alert(1)"));
        Assert.Null(LinkItem.WebAddressOf("file:///etc/passwd"));
        Assert.Null(LinkItem.WebAddressOf("not a link"));
    }

    // The region buttons sit in one box with the baselines line, "so it is kind of tied
    // together" (owner request, 2026-12-11): the box is there for either.
    [Fact]
    public void The_baselines_box_shows_for_a_board_with_regions_or_a_component_with_baselines()
    {
        using ComponentPanel withBoth = this.PanelOf("U7");
        Assert.True(withBoth.ShowsBaselineBox);

        using ComponentPanel regionsOnly = this.PanelOf("U19");
        Assert.True(regionsOnly.HasRegions);
        Assert.True(regionsOnly.ShowsBaselineBox);

        BoardFile board = JsonSerializer.Deserialize(
            Fixtures.BoardJson().Replace("\"PAL\"", "\"\"", StringComparison.Ordinal).Replace("\"NTSC\"", "\"\"", StringComparison.Ordinal),
            DataJson.Default.BoardFile)!;
        using var baselinesOnly = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.False(baselinesOnly.HasRegions);
        Assert.True(baselinesOnly.ShowsBaselineBox);

        board.ScopeBaselines.Clear();
        using var neither = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.False(neither.ShowsBaselineBox);
    }

    [Fact]
    public void A_component_the_board_says_nothing_of_says_so()
    {
        using ComponentPanel panel = this.PanelOf("R99");

        Assert.Equal("R99", panel.Title);
        Assert.True(panel.HasNoDetails);
        Assert.Empty(panel.Pins);
        Assert.Equal("Pins", panel.PinsHeading);
    }
}
