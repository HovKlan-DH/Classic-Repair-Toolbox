using System.Security.Cryptography;
using System.Text.Json;
using Avalonia;
using Avalonia.Media.Imaging;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

// What a page lets go of as it moves on or closes: every picture and thumbnail it decoded is
// freed - on the phone nothing else shows that one was not, until iOS ends the app for its
// memory - and what was asked for before it moved on or closed is never shown, nor waited for.
public sealed class LettingGoTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly RecordingNavigator navigator = new();
    private readonly PhoneSettings settings = new();

    // One for the whole test, as the app has one: two on one cache folder write the same
    // download's part file at once, and one of them fails.
    private readonly DataClient data;

    // The pages decode their pictures with Avalonia's platform.
    public LettingGoTests()
    {
        UiTest.StartPlatform();
        this.data = this.server.ClientCachingIn(this.cache.Path);
    }

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // ------------------------------------------------------------------------------------------
    // The component panel
    // ------------------------------------------------------------------------------------------

    [Fact]
    public async Task A_panels_thumbnails_are_freed_when_it_shows_another_region_and_when_it_closes()
    {
        ComponentPanel panel = this.PanelOf("U7");
        List<Bitmap> pal = await LettingGoTests.ThumbnailsOf(panel);
        Assert.Equal(3, pal.Count);

        panel.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);
        Assert.All(pal, thumbnail => Assert.True(LettingGoTests.IsFreed(thumbnail), "A PAL thumbnail was kept after NTSC was chosen."));

        List<Bitmap> ntsc = await LettingGoTests.ThumbnailsOf(panel);
        Assert.Equal(2, ntsc.Count);

        panel.Dispose();
        Assert.Empty(panel.Gallery);
        Assert.All(ntsc, thumbnail => Assert.True(LettingGoTests.IsFreed(thumbnail), "A thumbnail was kept after the panel closed."));
    }

    // Downloads held until the panel has moved on to another region - or, another panel, closed.
    [Fact]
    public async Task A_thumbnail_coming_after_the_panel_changed_region_or_closed_is_never_shown()
    {
        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        this.server.FilesGate = gate;

        ComponentPanel changed = this.PanelOf("U7");
        List<PictureItem> pal = changed.Gallery.ToList();
        changed.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);

        ComponentPanel closed = this.PanelOf("U7");
        List<PictureItem> wasShown = closed.Gallery.ToList();
        closed.Dispose();

        gate.SetResult();
        List<Bitmap> ntsc = await LettingGoTests.ThumbnailsOf(changed);
        Assert.Equal(2, ntsc.Count);
        await Task.Delay(300, TestContext.Current.CancellationToken);

        Assert.All(pal.Concat(wasShown), picture =>
        {
            Assert.Null(picture.Thumbnail);
            Assert.Null(picture.Problem);
        });

        changed.Dispose();
    }

    // The thumbnails are on the phone already, so the first one's decode is all the panel waits
    // for when it changes region - or, another panel, closes - and the dispatcher takes that
    // decode's answer only after the test's own step.
    [Fact]
    public async Task A_thumbnail_decoded_after_the_panel_changed_region_or_closed_is_never_shown()
    {
        BoardFile board = Fixtures.Board();
        await this.data.GetFileAsync(board, "Component images/6510.png", TestContext.Current.CancellationToken);

        UiTest.Run(() =>
        {
            ComponentPanel Opened() => LettingGoTests.UnderWay(
                () => new ComponentPanel(this.data, this.navigator, this.settings, board, Fixtures.BoardTitle, "U7"),
                panel => !panel.Gallery[0].IsLoading);

            ComponentPanel changed = Opened();
            List<PictureItem> pal = changed.Gallery.ToList();
            changed.Regions.Single(r => r.Name == "NTSC").ChooseCommand.Execute(null);

            ComponentPanel closed = Opened();
            List<PictureItem> wasShown = closed.Gallery.ToList();
            closed.Dispose();

            UiTest.WaitFor(() => changed.Gallery.All(picture => picture.Thumbnail is not null));
            UiTest.WaitFor(() => pal[0].IsLoading == false && wasShown[0].IsLoading == false);

            Assert.All(pal.Concat(wasShown), picture => Assert.Null(picture.Thumbnail));
            changed.Dispose();
        });
    }

    // A chip can have 64 baselines; those past what the strip shows wait until it is scrolled
    // near them. Closed first, the panel downloads none of them - here the seventh, a file of
    // its own.
    [Fact]
    public async Task A_panel_closed_before_its_strip_was_scrolled_downloads_no_more_thumbnails()
    {
        byte[] far = Fixtures.ImageBytes.Reverse().ToArray();
        string farSha = Convert.ToHexStringLower(SHA256.HashData(far));
        this.server.Put(DataTree.StoredFilePath(farSha, "x.png"), far);

        BoardFile board = Fixtures.Board();
        board.Files.Add(new StoredFileRow { Name = "Scope baseline/far.png", Sha256 = farSha });

        for (int pin = 100; pin < 104; pin++)
            board.ScopeBaselines.Add(new ComponentImageRow { BoardLabel = "U7", Region = "PAL", Pin = $"{pin}", Name = "More", File = pin == 103 ? "Scope baseline/far.png" : "Scope baseline/U7_2_PAL.png" });

        var panel = new ComponentPanel(this.data, this.navigator, this.settings, board, Fixtures.BoardTitle, "U7");
        Assert.Equal(ComponentPanel.FirstThumbnails, panel.Gallery.ToList().FindIndex(picture => picture.File == "Scope baseline/far.png"));
        await LettingGoTests.Until(() => panel.Gallery.Take(ComponentPanel.FirstThumbnails).All(picture => picture.Thumbnail is not null));

        panel.Dispose();
        await Task.Delay(300, TestContext.Current.CancellationToken);

        Assert.False(this.Asked(farSha), "A thumbnail was downloaded after the panel closed.");
    }

    // ------------------------------------------------------------------------------------------
    // The schematic page
    // ------------------------------------------------------------------------------------------

    [Fact]
    public async Task A_schematic_frees_its_old_picture_when_loaded_again_and_its_picture_and_panel_when_closed()
    {
        SchematicViewModel page = this.BoardLayout(Fixtures.Board());

        await page.LoadCommand.ExecuteAsync(null);
        Bitmap first = Assert.IsType<Bitmap>(page.Image);

        await page.LoadCommand.ExecuteAsync(null);
        Bitmap second = Assert.IsType<Bitmap>(page.Image);
        Assert.NotSame(first, second);
        Assert.True(LettingGoTests.IsFreed(first), "The picture loaded first was kept.");

        // Another component chosen, or none, lets the last one's panel go; so does closing.
        page.Select("U7");
        ComponentPanel replaced = await LettingGoTests.PanelLoaded(page);
        page.Select("U19");
        Assert.Empty(replaced.Gallery);

        page.Select("U7");
        ComponentPanel cleared = await LettingGoTests.PanelLoaded(page);
        page.ClearSelectionCommand.Execute(null);
        Assert.Empty(cleared.Gallery);

        page.Select("U7");
        ComponentPanel open = await LettingGoTests.PanelLoaded(page);
        page.Dispose();

        Assert.Null(page.Image);
        Assert.Null(page.Selected);
        Assert.True(LettingGoTests.IsFreed(second), "The picture was kept after the page closed.");
        Assert.Empty(open.Gallery);
    }

    // The picture is on the phone already, so its decode is the last thing the load waits for -
    // and the page closes before that decode's answer can be taken, as the dispatcher takes
    // nothing else until the test's own step is done.
    [Fact]
    public async Task A_picture_decoded_after_the_schematic_closed_is_never_shown()
    {
        BoardFile board = Fixtures.Board();
        await this.data.GetFileAsync(board, board.Schematics[0].ImageFile, TestContext.Current.CancellationToken);

        UiTest.Run(() =>
        {
            SchematicViewModel page = LettingGoTests.UnderWay(
                () =>
                {
                    SchematicViewModel opened = this.BoardLayout(board);
                    opened.LoadCommand.Execute(null);
                    return opened;
                },
                opened => opened.LoadCommand.ExecutionTask!.IsCompleted);
            page.Dispose();
            UiTest.WaitFor(() => page.LoadCommand.ExecutionTask is { IsCompleted: true });

            Assert.Null(page.Image);
            Assert.Null(page.Problem);
        });
    }

    // A net traced, then the page closed while its drawing is worked out.
    [Fact]
    public void A_drawing_of_the_traces_finished_after_the_schematic_closed_is_never_shown()
    {
        BoardFile board = Fixtures.Board();
        board.Schematics[0].CadName = "board - PCB Top";
        KiCadFixtures.PutOn(this.server, board);

        UiTest.Run(() =>
        {
            TraceDrawing? before = null;
            SchematicViewModel page = LettingGoTests.UnderWay(
                () =>
                {
                    SchematicViewModel opened = this.BoardLayout(board);
                    Task loading = opened.LoadTracesAsync(new Size(413, 113));
                    UiTest.WaitFor(() => loading.IsCompleted && opened.Drawn.IsCompleted);
                    Assert.True(opened.HasTraces);
                    before = Assert.IsType<TraceDrawing>(opened.Traces);
                    opened.Trace("GND");
                    return opened;
                },
                opened => opened.Drawn.IsCompleted);
            page.Dispose();
            UiTest.WaitFor(() => page.Drawn.IsCompleted);

            Assert.Same(before, page.Traces);
        });
    }

    // Every schematic of a board shares its traced nets; one closed no longer follows them.
    [Fact]
    public void A_closed_schematic_stops_following_the_boards_traced_nets()
    {
        BoardFile board = Fixtures.Board();
        var traces = new BoardTraces(this.data, board);
        var open = new SchematicViewModel(this.data, this.navigator, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], traces);
        var closed = new SchematicViewModel(this.data, this.navigator, this.settings, board, Fixtures.BoardTitle, board.Schematics[1], traces);

        closed.Dispose();
        open.Trace("/RESET");

        Assert.NotNull(open.TracedText);
        Assert.Null(closed.TracedText);
        open.Dispose();
        traces.Dispose();
    }

    // ------------------------------------------------------------------------------------------
    // The image viewer
    // ------------------------------------------------------------------------------------------

    // U7's three pictures are one file, on the phone already: each load waits for its decode
    // only, and the step on - or the close - comes before the dispatcher can take that decode.
    [Fact]
    public async Task A_picture_stepped_past_or_closed_on_while_it_decoded_is_never_shown()
    {
        BoardFile board = Fixtures.Board();
        await this.data.GetFileAsync(board, "Component images/6510.png", TestContext.Current.CancellationToken);

        UiTest.Run(() =>
        {
            List<Bitmap> shown = [];
            ImageViewerViewModel Opened() => LettingGoTests.UnderWay(
                () =>
                {
                    ImageViewerViewModel opened = this.ViewerOf(board, ComponentContent.ImagesOf(board, "U7", "PAL"));
                    shown = LettingGoTests.Shown(opened);
                    opened.LoadCommand.Execute(null);
                    return opened;
                },
                opened => opened.LoadCommand.ExecutionTask!.IsCompleted);

            ImageViewerViewModel stepped = Opened();
            stepped.NextCommand.Execute(null);
            UiTest.WaitFor(() => stepped.LoadCommand.ExecutionTask is { IsCompleted: true } && stepped.NextCommand.ExecutionTask is { IsCompleted: true });

            Assert.Equal("Pin 2 - A0", stepped.Heading);
            Assert.Same(Assert.Single(shown), stepped.Image);
            stepped.Dispose();

            ImageViewerViewModel closed = Opened();
            closed.Dispose();
            UiTest.WaitFor(() => closed.LoadCommand.ExecutionTask is { IsCompleted: true });

            Assert.Empty(shown);
        });
    }

    [Fact]
    public async Task The_viewer_frees_each_picture_it_steps_away_from_one_that_fails_and_its_last_as_it_closes()
    {
        BoardFile board = Fixtures.Board();
        List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");
        images[2].File = "Scope baseline/not on the board.png";
        ImageViewerViewModel viewer = this.ViewerOf(board, images);

        await viewer.LoadCommand.ExecuteAsync(null);
        Bitmap first = Assert.IsType<Bitmap>(viewer.Image);

        await viewer.NextCommand.ExecuteAsync(null);
        Bitmap second = Assert.IsType<Bitmap>(viewer.Image);
        Assert.True(LettingGoTests.IsFreed(first), "The picture stepped away from was kept.");

        // The picture shown is not the one the bar under it names any more.
        await viewer.NextCommand.ExecuteAsync(null);
        Assert.NotNull(viewer.Problem);
        Assert.Null(viewer.Image);
        Assert.True(LettingGoTests.IsFreed(second), "The picture before one that failed was kept.");

        await viewer.PreviousCommand.ExecuteAsync(null);
        Bitmap last = Assert.IsType<Bitmap>(viewer.Image);

        viewer.Dispose();
        Assert.Null(viewer.Image);
        Assert.True(LettingGoTests.IsFreed(last), "The picture was kept after the viewer closed.");
    }

    // Past ImageViewerViewModel.WaitShownAfter the viewer says it is waiting - and says so no
    // more once the picture came.
    [Fact]
    public async Task The_viewers_waiting_notice_goes_once_a_slow_picture_came()
    {
        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        this.server.FilesGate = gate;
        BoardFile board = Fixtures.Board();
        ImageViewerViewModel viewer = this.ViewerOf(board, ComponentContent.ImagesOf(board, "U7", "PAL"));

        Task stepping = viewer.NextCommand.ExecuteAsync(null);
        await LettingGoTests.Until(() => viewer.IsWaiting);

        gate.SetResult();
        await stepping.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.NotNull(viewer.Image);
        Assert.False(viewer.IsWaiting);
        viewer.Dispose();
    }

    // ------------------------------------------------------------------------------------------
    // The board page
    // ------------------------------------------------------------------------------------------

    [Fact]
    public async Task A_board_loaded_again_replaces_its_tiles_and_frees_their_thumbnails_and_so_does_closing()
    {
        BoardViewModel board = this.Board();

        await board.LoadCommand.ExecuteAsync(null);
        List<SchematicItem> first = board.Schematics.ToList();
        List<Bitmap> firstThumbnails = await LettingGoTests.ThumbnailsOf(first);

        await board.LoadCommand.ExecuteAsync(null);
        Assert.Equal(["Board layout", "Schematics 1 of 2"], board.Schematics.Select(tile => tile.Name));
        Assert.DoesNotContain(board.Schematics, first.Contains);
        Assert.All(firstThumbnails, thumbnail => Assert.True(LettingGoTests.IsFreed(thumbnail), "A thumbnail of the tiles loaded first was kept."));

        List<Bitmap> second = await LettingGoTests.ThumbnailsOf(board.Schematics.ToList());
        board.Dispose();

        Assert.Empty(board.Schematics);
        Assert.All(second, thumbnail => Assert.True(LettingGoTests.IsFreed(thumbnail), "A thumbnail was kept after the board closed."));
    }

    [Fact]
    public async Task A_thumbnail_coming_after_the_board_was_loaded_again_is_never_shown()
    {
        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        this.server.FilesGate = gate;
        BoardViewModel board = this.Board();

        await board.LoadCommand.ExecuteAsync(null);
        List<SchematicItem> first = board.Schematics.ToList();
        await board.LoadCommand.ExecuteAsync(null);

        gate.SetResult();
        await LettingGoTests.ThumbnailsOf(board.Schematics.ToList());
        await Task.Delay(300, TestContext.Current.CancellationToken);

        Assert.All(first, tile => Assert.Null(tile.Thumbnail));
        board.Dispose();
    }

    // The board's second picture under a file of its own: closed while its first thumbnail
    // downloads, the board never asks for the second.
    [Fact]
    public async Task A_board_closed_while_its_thumbnails_come_asks_for_no_more_of_them()
    {
        byte[] other = Fixtures.ImageBytes.Reverse().ToArray();
        string otherSha = Convert.ToHexStringLower(SHA256.HashData(other));
        BoardFile served = Fixtures.Board();
        served.Files.Single(file => file.Name == "Schematics 1.png").Sha256 = otherSha;
        this.Serve(served);
        this.server.Put(DataTree.StoredFilePath(otherSha, "x.png"), other);

        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        this.server.FilesGate = gate;
        BoardViewModel board = this.Board();
        await board.LoadCommand.ExecuteAsync(null);
        List<SchematicItem> tiles = board.Schematics.ToList();
        await LettingGoTests.Until(() => this.Asked(Fixtures.ImageSha256));

        board.Dispose();
        gate.SetResult();
        await Task.Delay(300, TestContext.Current.CancellationToken);

        Assert.False(this.Asked(otherSha), "The second picture was asked for after the board closed.");
        Assert.All(tiles, tile => Assert.Null(tile.Thumbnail));
    }

    // A board closed stops reading its KiCad files - on the phone a PCB can be 45 MB. The
    // schematic page is left open only to see it: on the phone it closes before its board.
    [Fact]
    public async Task A_board_closed_while_its_KiCad_files_come_reads_none_of_them()
    {
        BoardFile served = Fixtures.Board();
        served.Schematics[0].CadName = "board - PCB Top";
        KiCadFixtures.PutOn(this.server, served);
        this.Serve(served);

        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        this.server.FilesGate = gate;
        BoardViewModel board = this.Board();
        await board.LoadCommand.ExecuteAsync(null);
        await board.Schematics[0].OpenCommand.ExecuteAsync(null);
        SchematicViewModel schematic = Assert.IsType<SchematicViewModel>(Assert.Single(this.navigator.Pages));

        Task tracing = schematic.LoadTracesAsync(new Size(413, 113));
        board.Dispose();
        gate.SetResult();
        await tracing.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.False(schematic.HasTraces);
        schematic.Dispose();
    }

    // ------------------------------------------------------------------------------------------

    // A page with its work begun and not over yet, so that the test can move on before it is. The
    // work is done beside the page, and now and then it is over before the page comes to wait for it,
    // on a slow machine most of all (2026-12-28): the test would show nothing, so another page is
    // opened in its place.
    private static T UnderWay<T>(Func<T> open, Func<T, bool> isOver)
        where T : IDisposable
    {
        for (int attempt = 0; attempt < 20; attempt++)
        {
            T page = open();

            if (!isOver(page))
                return page;

            page.Dispose();
        }

        throw new InvalidOperationException("Twenty pages in a row had their work done before they could move on.");
    }

    // A freed picture answers nothing more about itself.
    private static bool IsFreed(Bitmap bitmap)
    {
        try
        {
            _ = bitmap.PixelSize;
            return false;
        }
        catch (ObjectDisposedException)
        {
            return true;
        }
    }

    private ComponentPanel PanelOf(string label) =>
        new(this.data, this.navigator, this.settings, Fixtures.Board(), Fixtures.BoardTitle, label);

    private SchematicViewModel BoardLayout(BoardFile board) =>
        new(this.data, this.navigator, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(this.data, board));

    private ImageViewerViewModel ViewerOf(BoardFile board, List<ComponentImageRow> images) =>
        new(this.data, board, Fixtures.BoardTitle, "U7 | CPU | 6510", images, 0);

    private BoardViewModel Board()
    {
        var listing = new BoardListing { BoardId = Fixtures.BoardId, HardwareName = "Commodore 64", BoardName = "250407 (long board)" };
        return new BoardViewModel(this.data, this.navigator, this.settings, UsageServer.Off(this.settings), "Commodore 64", listing);
    }

    // The board's file as the server has it, changed.
    private void Serve(BoardFile board) =>
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), JsonSerializer.Serialize(board, DataJson.Default.BoardFile));

    private bool Asked(string sha256)
    {
        lock (this.server.Requests)
            return this.server.Requests.Any(request => request.Path.Contains(sha256, StringComparison.Ordinal));
    }

    // Each picture's thumbnail, once all have come.
    private static async Task<List<Bitmap>> ThumbnailsOf(ComponentPanel panel)
    {
        await LettingGoTests.Until(() => panel.Gallery.All(picture => picture.Thumbnail is not null));
        return panel.Gallery.Select(picture => picture.Thumbnail!).ToList();
    }

    private static async Task<List<Bitmap>> ThumbnailsOf(List<SchematicItem> tiles)
    {
        await LettingGoTests.Until(() => tiles.All(tile => tile.Thumbnail is not null));
        return tiles.Select(tile => tile.Thumbnail!).ToList();
    }

    // The chosen component's panel, its thumbnails come - so letting it go has them to free.
    private static async Task<ComponentPanel> PanelLoaded(SchematicViewModel page)
    {
        ComponentPanel panel = Assert.IsType<ComponentPanel>(page.Selected);
        await LettingGoTests.ThumbnailsOf(panel);
        return panel;
    }

    // Every picture the viewer is given to show, from now on.
    private static List<Bitmap> Shown(ImageViewerViewModel viewer)
    {
        var shown = new List<Bitmap>();
        viewer.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(ImageViewerViewModel.Image) && viewer.Image is { } image)
                shown.Add(image);
        };
        return shown;
    }

    private static async Task Until(Func<bool> done)
    {
        for (int tries = 0; tries < 1000 && !done(); tries++)
            await Task.Delay(10, TestContext.Current.CancellationToken);

        Assert.True(done(), "It did not happen within ten seconds.");
    }
}
