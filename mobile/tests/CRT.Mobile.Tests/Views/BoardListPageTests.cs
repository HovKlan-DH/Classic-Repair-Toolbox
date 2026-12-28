using Avalonia;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

public sealed class BoardListPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // The boards' dates come one by one after the list shows (BoardListViewModel). Each row has
    // its date's line from the start, so a date coming moves nothing (owner request, 2026-12-12:
    // "the UI flickers a little ... Can this please be more stable and not flicker?") - shown only
    // once read, a row grew by a line, and every row under it moved down.
    [Fact]
    public void A_date_coming_moves_no_row()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            var hardware = new HardwareGroup("Commodore 64",
            [
                new BoardListing { BoardId = "Commodore/C64/250407", HardwareName = "Commodore 64", BoardName = "250407 (long board)" },
                new BoardListing { BoardId = "Commodore/C64/250425", BoardName = "250425 (long board)", HardwareNotes = "The second long board" },
                new BoardListing { BoardId = "Commodore/C64/250469", BoardName = "250469 (short board)" },
            ]);
            using var boards = new BoardListViewModel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), settings, UsageServer.Off(settings), hardware);
            var page = new BoardListPage { DataContext = boards };
            Window window = UiTest.ShowInPages(page);

            try
            {
                List<Rect> before = BoardListPageTests.Rows(page);
                Assert.Equal(3, before.Count);
                Assert.All(BoardListPageTests.DateLines(page), line => Assert.Equal(0, line.Opacity));

                boards.Boards[0].DateText = "Data from 2026-November-22";
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(before, BoardListPageTests.Rows(page));

                boards.Boards[1].DateText = "Data from 2026-December-1";
                boards.Boards[2].DateText = "Data from 2026-October-3";
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(before, BoardListPageTests.Rows(page));
                Assert.All(BoardListPageTests.DateLines(page), line => Assert.Contains("dated", line.Classes));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The boards' dates come from their own files, fetched one by one behind the list: each fades
    // in as its file comes, and a board whose file cannot be had shows none - nothing else is said
    // of it. A board's notes are under its name, and a board without has no empty line for them.
    // A tap anywhere across a row opens the board, out at its right end too.
    [Fact]
    public void Each_date_fades_in_as_its_file_comes_and_a_tap_across_a_row_opens_the_board()
    {
        UiTest.Run(() =>
        {
            this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());
            this.server.Gate = new TaskCompletionSource();
            var settings = new PhoneSettings();
            var navigator = new RecordingNavigator();
            var hardware = new HardwareGroup("Commodore 64",
            [
                new BoardListing { BoardId = Fixtures.BoardId, HardwareName = "Commodore 64", BoardName = "250407 (long board)" },
                new BoardListing { BoardId = "Commodore/C64/250425", BoardName = "250425 (long board)", HardwareNotes = "The second long board" },
            ]);
            using var boards = new BoardListViewModel(this.server.ClientCachingIn(this.cache.Path), navigator, settings, UsageServer.Off(settings), hardware);
            var page = new BoardListPage { DataContext = boards };
            Window window = UiTest.ShowInPages(page);
            _ = boards.LoadCommand.ExecuteAsync(null);
            Dispatcher.UIThread.RunJobs();

            try
            {
                List<TextBlock> dates = BoardListPageTests.DateLines(page);
                Assert.All(dates, line => Assert.Equal(0, line.Opacity));
                Assert.Equal([null, "The second long board"], BoardListPageTests.RowTexts(page).Select(row => row.Notes));

                // Drawn all the while, as on the phone, and each opacity it has on the way kept: a slow
                // machine can be past the fade's 0.2 s by the time the test looks (2026-12-28).
                var opacities = new List<double>();
                dates[0].PropertyChanged += (_, e) =>
                {
                    if (e.Property == Visual.OpacityProperty)
                        opacities.Add(e.GetNewValue<double>());
                };
                this.server.Gate.SetResult();
                UiTest.DrawUntil(() => boards.Boards[0].DateText is not null);
                UiTest.Pass(TimeSpan.FromMilliseconds(300));

                Assert.Equal("Data from 2026-November-22", dates[0].Text);
                Assert.True(opacities.Exists(opacity => opacity is > 0 and < 1), "The date was there at once, not faded in.");
                Assert.Equal(1, dates[0].Opacity);

                // The second board's file is not on the server: asked for, and no date for it.
                UiTest.WaitFor(() => this.Asked("250425/board.json"));
                UiTest.Pass(TimeSpan.FromMilliseconds(100));
                Assert.Null(boards.Boards[1].DateText);
                Assert.Equal(0, dates[1].Opacity);

                // As the first page lists the hardware (owner request, 2026-12-15): under a heading,
                // in a card 16 points in from the screen's edges, each row ending in ›, no line
                // under the last.
                Assert.True(page.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "Boards").IsEffectivelyVisible);
                List<Button> rows = page.GetVisualDescendants().OfType<Button>().Where(button => button.Classes.Contains("row")).ToList();
                Assert.All(rows, row => Assert.Equal(16, row.TranslatePoint(default, page)!.Value.X, precision: 3));
                Assert.All(rows, row => Assert.Equal(page.Bounds.Width - 32, row.Bounds.Width, precision: 3));
                Assert.All(rows, row => Assert.Equal("›", row.GetVisualDescendants().OfType<TextBlock>().Last().Text));
                Assert.Equal([new Thickness(0, 0, 0, 1), new Thickness(0)], rows.Select(row => row.BorderThickness));

                // Out at the row's right end, on the row's height.
                Button second = rows[1];
                var end = new Point(second.Bounds.Width - 4, second.Bounds.Height / 2);
                var touch = new Touch(window);
                touch.Release(second, touch.Press(second, end), end);

                BoardViewModel opened = Assert.IsType<BoardViewModel>(Assert.Single(navigator.Pages));
                Assert.Equal("250425 (long board)", opened.Title);
                Assert.Equal("Commodore 64", opened.Subtitle);
            }
            finally
            {
                this.server.Gate?.TrySetResult();
                window.Close();
            }
        });
    }

    // A board opened before has its file on the phone, and its date comes with the names (owner
    // request, 2026-12-12: "can't it be shown in the same time as the other text?") - read before
    // the page is shown, so there from its first frame, not faded in, while the server is asked
    // behind it.
    [Fact]
    public async Task A_date_on_the_phone_is_there_with_the_names_while_the_server_is_asked()
    {
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        this.server.Put(DataTree.MainFilePath, Fixtures.MainJson());
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());
        await data.GetBoardAsync(Fixtures.BoardId, TestContext.Current.CancellationToken);

        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            var main = new MainView(data, settings, new FeedbackServer().Sender(), UsageServer.Off(settings)) { PageTransition = null, ModalTransition = null };
            var window = new Window { Width = 400, Height = 800, Content = main };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                window.UpdateLayout();
                this.server.Gate = new TaskCompletionSource();

                Button commodore = main.CurrentPage.GetVisualDescendants().OfType<Button>().First(button => button.DataContext is HardwareItem { Name: "Commodore 64" });
                new Touch(window).Tap(commodore);
                UiTest.WaitFor(() => main.CurrentPage is BoardListPage);
                window.UpdateLayout();

                var page = (BoardListPage)main.CurrentPage!;
                List<TextBlock> dates = BoardListPageTests.DateLines(page);
                Assert.Equal("Data from 2026-November-22", dates[0].Text);
                Assert.Equal(1, dates[0].Opacity);
                Assert.Equal(0, dates[1].Opacity);

                // The server asked for the board's file behind it, its answer held.
                UiTest.WaitFor(() => this.Asked("250407/board.json"));
                Assert.Equal(1, dates[0].Opacity);
            }
            finally
            {
                this.server.Gate?.TrySetResult();
                window.Close();
            }
        });
    }

    // Each board's name and notes, as its row shows them - no notes when its notes' line is hidden.
    private static List<(string Name, string? Notes)> RowTexts(BoardListPage page) =>
        page.GetVisualDescendants().OfType<Button>().Where(button => button.Classes.Contains("row"))
            .Select(row =>
            {
                List<TextBlock> texts = row.GetVisualDescendants().OfType<TextBlock>().ToList();
                TextBlock notes = texts[1];
                return (texts[0].Text!, notes.IsEffectivelyVisible ? notes.Text : null);
            })
            .ToList();

    // Whether the server has been asked for a file whose path ends so - its list is written to
    // from the server's threads.
    private bool Asked(string pathEnd)
    {
        lock (this.server.Requests)
            return this.server.Requests.Any(request => request.Path.EndsWith(pathEnd, StringComparison.Ordinal));
    }

    // Each board's row, where it is on the page.
    private static List<Rect> Rows(BoardListPage page) =>
        page.GetVisualDescendants().OfType<Button>().Where(button => button.Classes.Contains("row"))
            .Select(row => new Rect(row.TranslatePoint(default, page)!.Value, row.Bounds.Size))
            .ToList();

    private static List<TextBlock> DateLines(BoardListPage page) =>
        page.GetVisualDescendants().OfType<TextBlock>().Where(text => text.Name == "DateLine").ToList();
}
