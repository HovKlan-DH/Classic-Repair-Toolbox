using System.Text.Json.Nodes;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The board page: the date of the board's data, and a tile for each of its schematics - its name
// over its picture - which a tap opens.
public sealed class BoardPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly RecordingNavigator navigator = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // "Loading..." while the board's file comes, then the tiles at once, each waiting for its own
    // picture - and a picture coming moves no tile, its box the same size from the start. (The
    // page once said "Loading..." until its last picture came, and the list jumped up under the
    // finger when it went - 2026-12-11.)
    [Fact]
    public void A_boards_tiles_show_before_their_pictures_and_none_moves_as_one_comes()
    {
        UiTest.Run(() =>
        {
            this.server.Gate = new TaskCompletionSource();
            this.server.FilesGate = new TaskCompletionSource();
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                window.UpdateLayout();
                Assert.True(BoardPageTests.Text(page, "Loading...").IsEffectivelyVisible);
                Assert.Empty(BoardPageTests.Tiles(page));

                this.server.Gate.SetResult();
                UiTest.WaitFor(() => board.Schematics.Count == 2 && !board.IsLoading);
                window.UpdateLayout();

                Assert.False(BoardPageTests.Text(page, "Loading...").IsEffectivelyVisible);
                Assert.True(BoardPageTests.Text(page, "Data from 2026-November-22").IsEffectivelyVisible);
                List<Tile> waiting = BoardPageTests.Tiles(page);
                Assert.Equal(["Board layout", "Schematics 1 of 2"], waiting.Select(tile => tile.Name));
                Assert.All(waiting, tile => Assert.True(tile.Waiting.IsVisible));
                Assert.All(waiting, tile => Assert.Null(tile.Picture.Source));

                this.server.FilesGate.SetResult();
                UiTest.WaitFor(() => board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();

                List<Tile> shown = BoardPageTests.Tiles(page);
                Assert.All(shown, tile => Assert.NotNull(tile.Picture.Source));
                Assert.All(shown, tile => Assert.False(tile.Waiting.IsVisible));
                Assert.Equal(waiting.Select(tile => tile.Place), shown.Select(tile => tile.Place));
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // One picture missing is no reason to lose the page: its tile says so, and a tap on it still
    // opens the schematic - under the board's name as the lists gave it.
    [Fact]
    public void A_tile_whose_picture_cannot_be_had_says_so_and_a_tap_still_opens_its_schematic()
    {
        // The second schematic names a picture the board's list of files does not have.
        this.server.Put(
            DataTree.BoardFilePath(Fixtures.BoardId),
            Fixtures.BoardJson().Replace("\"imageFile\":\"Schematics 1.png\"", "\"imageFile\":\"Schematics 2.png\"", StringComparison.Ordinal));

        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 2 && board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();
                List<Tile> tiles = BoardPageTests.Tiles(page);

                Assert.NotNull(tiles[0].Picture.Source);
                Assert.True(string.IsNullOrEmpty(tiles[0].Problem.Text));
                Assert.Null(tiles[1].Picture.Source);
                Assert.Equal("No picture", tiles[1].Problem.Text);
                Assert.False(tiles[1].Waiting.IsVisible);

                new Touch(window).Tap(tiles[1].Button);

                using SchematicViewModel schematic = Assert.IsType<SchematicViewModel>(Assert.Single(this.navigator.Pages));
                Assert.Equal("Schematics 1 of 2", schematic.Title);
                Assert.Equal(Fixtures.BoardTitle, schematic.Subtitle);
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // A board's pictures are most of its page, so a finger lands on a tile to scroll - at the
    // screen's right edge too, where a right thumb does: drawn up, it scrolls the tiles as far as
    // it moved and opens none. And a tile takes a tap anywhere across it, as a list's row does -
    // beside its frame too, out to either edge of the screen. (The list's scroll bar took the right
    // 12 pt: a tap there opened nothing, and a finger held there paged the tiles a whole screen -
    // 2026-12-14.)
    [Fact]
    public void A_finger_drawn_up_the_tiles_scrolls_them_and_a_tile_takes_a_tap_out_to_the_screens_edges()
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), BoardPageTests.BoardWithSchematics(6));

        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 6 && board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();
                ScrollViewer scroller = page.GetVisualDescendants().OfType<ScrollViewer>().First();
                Assert.True(scroller.Extent.Height > scroller.Viewport.Height + 300, $"The tiles ({scroller.Extent.Height}) are more than a screen ({scroller.Viewport.Height}).");

                // Drawn up 200 at the right edge, and held still a moment before it lifts, so the
                // tiles do not glide on.
                var touch = new Touch(window);
                var start = new Point(window.Bounds.Width - 4, 500);
                var finger = touch.Press(window, start);

                for (int step = 1; step <= 100; step++)
                    touch.Move(window, finger, start - new Vector(0, 2 * step));

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(window, finger, start - new Vector(0, 200));
                UiTest.Pass(TimeSpan.FromMilliseconds(200));

                Assert.True(scroller.Offset.Y is >= 150 and <= 250, $"The tiles scrolled {scroller.Offset.Y} under a finger drawn up 200.");
                Assert.Empty(this.navigator.Pages);

                // The two tiles nearest the middle of the screen: the first tapped at the screen's
                // right edge on its name, the other at the left edge on its picture - far apart, or
                // the touch device takes the second tap for half of a double tap.
                List<(Tile Tile, Rect At)> inView = BoardPageTests.Tiles(page)
                    .Select(tile => (Tile: tile, At: new Rect(tile.Button.TranslatePoint(default, window)!.Value, tile.Button.Bounds.Size)))
                    .OrderBy(tile => Math.Abs(tile.At.Center.Y - (window.Bounds.Height / 2)))
                    .Take(2)
                    .ToList();

                void TapAt(Point at) => touch.Release(window, touch.Press(window, at), at);

                TapAt(new Point(window.Bounds.Width - 2, inView[0].At.Top + 25));
                Assert.Equal([inView[0].Tile.Name], this.navigator.Pages.Select(opened => opened.Title));

                TapAt(new Point(2, inView[1].At.Top + 150));
                Assert.Equal([inView[0].Tile.Name, inView[1].Tile.Name], this.navigator.Pages.Select(opened => opened.Title));
            }
            finally
            {
                window.Close();
                board.Dispose();

                foreach (PageViewModel opened in this.navigator.Pages)
                    opened.Dispose();
            }
        });
    }

    // A schematic's picture is shown whole in its tile, whatever its shape - a long board as wide
    // as the tile, a tall sheet as high as its box - and in the middle of the box.
    [Fact]
    public void A_picture_of_any_shape_is_shown_whole_in_the_middle_of_its_box()
    {
        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 2 && board.Schematics.All(schematic => !schematic.IsLoading));

                // The headless platform decodes every picture to 1 x 1 pixels: pictures of a shape.
                PixelSize[] shapes = [new(2000, 400), new(400, 2000)];

                for (int i = 0; i < shapes.Length; i++)
                {
                    Bitmap? decoded = board.Schematics[i].Thumbnail;
                    board.Schematics[i].Thumbnail = new WriteableBitmap(shapes[i], new Vector(96, 96));
                    decoded?.Dispose();
                }

                window.UpdateLayout();
                List<Tile> tiles = BoardPageTests.Tiles(page);

                for (int i = 0; i < shapes.Length; i++)
                {
                    Image picture = tiles[i].Picture;
                    Size box = ((Control)picture.GetVisualParent()!).Bounds.Size;
                    Rect drawn = picture.Bounds;
                    string which = $"The {shapes[i].Width} x {shapes[i].Height} picture, drawn at {drawn} in a {box} box,";

                    Assert.True(Math.Abs(drawn.Width / drawn.Height - (double)shapes[i].Width / shapes[i].Height) < 0.05, $"{which} keeps its shape.");
                    Assert.True(drawn.Left >= -0.5 && drawn.Top >= -0.5 && drawn.Right <= box.Width + 0.5 && drawn.Bottom <= box.Height + 0.5, $"{which} is inside it.");
                    Assert.True(Math.Abs(drawn.Left - (box.Width - drawn.Right)) <= 1 && Math.Abs(drawn.Top - (box.Height - drawn.Bottom)) <= 1, $"{which} is in its middle.");
                }

                Assert.Equal(((Control)tiles[0].Picture.GetVisualParent()!).Bounds.Width, tiles[0].Picture.Bounds.Width, 0.5);
                Assert.Equal(190, tiles[1].Picture.Bounds.Height, 0.5);
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // Each tile in the desktop's thumbnail colours: its name on the thumbnails' strip, in a frame
    // whose rounded corners the strip's own follow - square, its fill covered them (2026-12-11).
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_tiles_have_the_desktops_thumbnail_colours_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 2 && board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();

                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(variant, key));

                Assert.Equal(Resource("Text_Muted_Fg"), BoardPageTests.Text(page, "Data from 2026-November-22").Foreground);

                foreach (Tile tile in BoardPageTests.Tiles(page))
                {
                    TextBlock name = BoardPageTests.Text(page, tile.Name!);
                    var strip = (Border)name.GetVisualParent()!;
                    Border frame = strip.FindAncestorOfType<Border>()!;

                    Assert.Equal(Resource("TileBorder"), frame.BorderBrush);
                    Assert.Equal(Resource("Thumbnail_Bg"), strip.Background);
                    Assert.Equal(Resource("TileBorder"), strip.BorderBrush);
                    Assert.Equal(Resource("Thumbnail_Fg"), name.Foreground);

                    double inside = frame.CornerRadius.TopLeft - frame.BorderThickness.Top;
                    Assert.Equal(new CornerRadius(inside, inside, 0, 0), strip.CornerRadius);
                    Assert.True(frame.ClipToBounds, "The frame clips its picture to its corners.");
                }
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // On mobile data with "Download over Wi-Fi only", a board saved on the phone is shown
    // as it is, under the notice that says so, its file not asked for again - and its pictures,
    // not on the phone yet, still come: what is not there yet always downloads.
    [Fact]
    public async Task On_mobile_data_a_saved_board_shows_under_its_notice_and_its_pictures_still_come()
    {
        await this.server.ClientCachingIn(this.cache.Path).GetBoardAsync(Fixtures.BoardId);
        int asked;

        lock (this.server.Requests)
            asked = this.server.Requests.Count;

        UiTest.Run(() =>
        {
            var data = new DataClient(new HttpClient(this.server), FakeServer.Root, this.cache.Path) { UpdatesWait = () => true };
            (BoardViewModel board, BoardPage page, Window window) = this.Open(data);

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 2 && board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();
                List<string> since;

                lock (this.server.Requests)
                    since = this.server.Requests.Skip(asked).Select(request => request.Path).ToList();

                Assert.DoesNotContain(since, path => path.EndsWith("board.json", StringComparison.Ordinal));
                Assert.Contains(since, path => path.Contains("/Files/", StringComparison.Ordinal));
                Assert.All(BoardPageTests.Tiles(page), tile => Assert.NotNull(tile.Picture.Source));

                TextBlock notice = BoardPageTests.Text(page, PageViewModel.UpdatesWaitForWifiNotice);
                TextBlock date = BoardPageTests.Text(page, "Data from 2026-November-22");
                Assert.True(notice.IsEffectivelyVisible);
                Assert.True(date.IsEffectivelyVisible);
                double noticeEnds = notice.FindAncestorOfType<Border>()!.TranslatePoint(new Point(0, notice.FindAncestorOfType<Border>()!.Bounds.Height), window)!.Value.Y;
                Assert.True(date.TranslatePoint(default, window)!.Value.Y >= noticeEnds - 0.5, "The date is under the notice.");
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // A board that cannot be had says why, with "Try again" and no date or tiles under it - and
    // "Try again" tapped once it can be had shows the board as if it had come the first time.
    [Fact]
    public void A_board_that_cannot_be_had_says_why_and_Try_again_shows_it()
    {
        this.server.Offline = true;

        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                UiTest.WaitFor(() => board.Problem is not null && !board.IsLoading);
                window.UpdateLayout();

                Button again = page.GetVisualDescendants().OfType<Button>().Single(button => button.Content as string == "Try again");
                Assert.True(again.IsEffectivelyVisible);
                Assert.True(BoardPageTests.Text(page, board.Problem!).IsEffectivelyVisible);
                Assert.Empty(BoardPageTests.Tiles(page));
                Assert.DoesNotContain(page.GetVisualDescendants().OfType<TextBlock>(), block => block.IsEffectivelyVisible && block.Text?.StartsWith("Data from", StringComparison.Ordinal) == true);

                this.server.Offline = false;
                new Touch(window).Tap(again);
                UiTest.WaitFor(() => board.Schematics.Count == 2 && board.Schematics.All(schematic => !schematic.IsLoading));
                window.UpdateLayout();

                Assert.False(again.IsEffectivelyVisible);
                Assert.Null(board.Problem);
                Assert.True(BoardPageTests.Text(page, "Data from 2026-November-22").IsEffectivelyVisible);
                Assert.Equal(["Board layout", "Schematics 1 of 2"], BoardPageTests.Tiles(page).Select(tile => tile.Name));
                Assert.All(BoardPageTests.Tiles(page), tile => Assert.NotNull(tile.Picture.Source));
            }
            finally
            {
                window.Close();
                board.Dispose();
            }
        });
    }

    // On an iPad's wide screen a board's schematics are side by side, as many as fit at 320 points
    // or more each (version 1.1.0): each tile its share of the row, a row as high as its tiles, the
    // last row's tiles as wide as the others. Turned to a phone's width, one a row again - and a
    // tap on a tile still opens it, the one in the middle of a row too.
    [Theory]
    [InlineData(1376, 4)]
    [InlineData(1032, 3)]
    [InlineData(744, 2)]
    public void On_a_wide_screen_the_schematics_are_side_by_side_as_many_as_fit(double width, int columns)
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), BoardPageTests.BoardWithSchematics(6));

        UiTest.Run(() =>
        {
            (BoardViewModel board, BoardPage page, Window window) = this.Open();

            try
            {
                UiTest.WaitFor(() => board.Schematics.Count == 6 && board.Schematics.All(schematic => !schematic.IsLoading));
                (window.Width, window.Height) = (width, 1000);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                List<Tile> tiles = BoardPageTests.Tiles(page);
                Assert.Equal(6, tiles.Count);
                double tileWidth = width / columns;
                string places = string.Join(", ", tiles.Select(tile => $"{tile.Name} at {tile.Place}"));

                for (int i = 0; i < tiles.Count; i++)
                {
                    Rect place = tiles[i].Place;
                    Rect rowStart = tiles[i - (i % columns)].Place;
                    Assert.True(Math.Abs((i % columns) * tileWidth - place.Left) < 0.001, $"Tile {i} is not at its column's left: {places}.");
                    Assert.True(Math.Abs(tileWidth - place.Width) < 0.001, $"Tile {i} is not its share of the row: {places}.");
                    Assert.True(Math.Abs(rowStart.Top - place.Top) < 0.001, $"Tile {i} is not level with its row: {places}.");
                    Assert.True(Math.Abs(rowStart.Height - place.Height) < 0.001, $"Tile {i} is not as high as its row: {places}.");

                    // Its frame too: from the tile's top to its bottom, less the tile's 6 points.
                    var frame = (Border)tiles[i].Button.Content!;
                    Assert.Equal(place.Height - 12, frame.Bounds.Height, precision: 3);

                    if (i >= columns)
                        Assert.True(Math.Abs(tiles[i - columns].Place.Bottom - place.Top) < 0.001, $"Tile {i} is not under the tile above it: {places}.");
                }

                // The second tile, in the middle of the first row, tapped on its picture.
                var touch = new Touch(window);
                Point at = tiles[1].Button.TranslatePoint(new Point(tileWidth / 2, 150), window)!.Value;
                touch.Release(window, touch.Press(window, at), at);
                Assert.Equal([tiles[1].Name], this.navigator.Pages.Select(opened => opened.Title));

                // A phone's width: one a row, the whole width.
                (window.Width, window.Height) = (400, 800);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                tiles = BoardPageTests.Tiles(page);
                Assert.All(tiles, tile => Assert.Equal(new Rect(0, tile.Place.Top, 400, tile.Place.Height), tile.Place));
                Assert.Equal(tiles.Count, tiles.Select(tile => tile.Place.Top).Distinct().Count());
            }
            finally
            {
                window.Close();
                board.Dispose();

                foreach (PageViewModel opened in this.navigator.Pages)
                    opened.Dispose();
            }
        });
    }

    // The board's page as the app opens one - pushed in a phone-sized window, then loaded.
    private (BoardViewModel Board, BoardPage Page, Window Window) Open(DataClient? data = null)
    {
        var settings = new PhoneSettings();
        var listing = new BoardListing { BoardId = Fixtures.BoardId, HardwareName = "Commodore 64", BoardName = "250407 (long board)" };
        var board = new BoardViewModel(data ?? this.server.ClientCachingIn(this.cache.Path), this.navigator, settings, UsageServer.Off(settings), "Commodore 64", listing);
        var page = new BoardPage { DataContext = board };
        Window window = UiTest.ShowInPages(page);
        _ = board.LoadCommand.ExecuteAsync(null);
        return (board, page, window);
    }

    private static TextBlock Text(BoardPage page, string text) =>
        page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == text);

    // Each schematic's tile, what is in it, and where it is on the page.
    private static List<Tile> Tiles(BoardPage page) =>
        page.GetVisualDescendants().OfType<Button>().Where(button => button.Classes.Contains("row"))
            .Select(button => new Tile(
                button,
                button.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Classes.Contains("rowTitle")).Text,
                button.GetVisualDescendants().OfType<Image>().Single(),
                button.GetVisualDescendants().OfType<ProgressBar>().Single(),
                button.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Classes.Contains("rowDetail")),
                new Rect(button.TranslatePoint(default, page)!.Value, button.Bounds.Size)))
            .ToList();

    private sealed record Tile(Button Button, string? Name, Image Picture, ProgressBar Waiting, TextBlock Problem, Rect Place);

    // The fixture's board with this many schematics, the ones added named "Schematics 3" and on,
    // each the second schematic's picture.
    private static string BoardWithSchematics(int count)
    {
        JsonNode board = JsonNode.Parse(Fixtures.BoardJson())!;
        JsonArray schematics = board["schematics"]!.AsArray();
        JsonNode copied = schematics[1]!;

        for (int number = schematics.Count + 1; schematics.Count < count; number++)
        {
            JsonNode added = copied.DeepClone();
            added["name"] = $"Schematics {number}";
            schematics.Add(added);
        }

        return board.ToJsonString();
    }
}
