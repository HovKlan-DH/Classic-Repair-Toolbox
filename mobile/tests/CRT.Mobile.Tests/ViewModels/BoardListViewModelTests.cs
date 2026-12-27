using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class BoardListViewModelTests : IDisposable
{
    private const string ShortBoard = "Commodore/C64/250469";

    private readonly TempFolder cache = new();
    private readonly FakeServer server = new();
    private readonly RecordingNavigator navigator = new();

    public BoardListViewModelTests()
    {
        this.server.Put(DataTree.MainFilePath, Fixtures.MainJson());
    }

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // "The last date of data to be visible" (owner request, 2026-12-11) - from each board's own
    // file, read behind the list.
    [Fact]
    public async Task Each_board_says_the_date_of_its_data_and_one_whose_file_cannot_be_had_says_none()
    {
        // The long board's file is not on the server; the short board's is, its date written
        // another way.
        this.server.Put(DataTree.BoardFilePath(BoardListViewModelTests.ShortBoard), Fixtures.BoardJson().Replace("2026-November-22", "2026-12-01", StringComparison.Ordinal));
        using BoardListViewModel boards = await this.OpenCommodore64Async();
        var dated = new TaskCompletionSource();
        boards.Boards[1].PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(BoardItem.DateText))
                dated.TrySetResult();
        };

        await boards.LoadCommand.ExecuteAsync(null);
        await dated.Task.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.Equal("Data from 2026-December-1", boards.Boards[1].DateText);
        Assert.Null(boards.Boards[0].DateText);   // read first, so done by now
        Assert.Null(boards.Problem);
    }

    // "Can't it be shown in the same time as the other text?" (owner request, 2026-12-12): the
    // dates of the boards on the phone are there as the page opens, before the server is asked -
    // here it never answers. A board not on the phone yet has none.
    [Fact]
    public async Task The_dates_of_the_boards_on_the_phone_are_there_as_the_page_opens()
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());

        using (BoardListViewModel first = await this.OpenCommodore64Async())
        {
            await BoardListViewModelTests.LoadUntilAsync(first, "Data from 2026-November-22");

            // Its reads end with the short board's, which the server does not have - asked for
            // after the long board's date came, so waited for here, or it may be counted as the
            // second page's.
            for (int tries = 0; !this.Asked().Any(path => path.EndsWith("/250469/board.json", StringComparison.Ordinal)); tries++)
            {
                Assert.True(tries < 500, "The short board's file was never asked for.");
                await Task.Delay(10, TestContext.Current.CancellationToken);
            }
        }

        this.server.Offline = true;
        int asked = this.Asked().Count;
        using BoardListViewModel boards = await this.OpenCommodore64Async();

        Assert.Equal("Data from 2026-November-22", boards.Boards[0].DateText);
        Assert.Null(boards.Boards[1].DateText);
        Assert.DoesNotContain(this.Asked().Skip(asked), path => path.EndsWith("board.json", StringComparison.Ordinal));
    }

    // What the server was asked for so far - read under its lock, as it writes them down.
    private List<string> Asked()
    {
        lock (this.server.Requests)
            return this.server.Requests.Select(request => request.Path).ToList();
    }

    // "The date shown, should be the date that the phone data has" (owner request, 2026-12-12): a
    // board changed on the server is saved on the phone first, so the date shown is the one the
    // phone's copy has.
    [Fact]
    public async Task A_date_changed_on_the_server_is_shown_once_the_phone_has_that_data()
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());
        using (BoardListViewModel first = await this.OpenCommodore64Async())
            await BoardListViewModelTests.LoadUntilAsync(first, "Data from 2026-November-22");

        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson().Replace("2026-November-22", "2026-December-1", StringComparison.Ordinal));
        using BoardListViewModel boards = await this.OpenCommodore64Async();
        Assert.Equal("Data from 2026-November-22", boards.Boards[0].DateText);

        await BoardListViewModelTests.LoadUntilAsync(boards, "Data from 2026-December-1");

        Assert.Equal("2026-December-1", this.server.ClientCachingIn(this.cache.Path).SavedRevisionDate(Fixtures.BoardId));
    }

    // The list's dates asked of the server, until the first board says `date`.
    private static async Task LoadUntilAsync(BoardListViewModel boards, string date)
    {
        await boards.LoadCommand.ExecuteAsync(null);

        for (int tries = 0; boards.Boards[0].DateText != date; tries++)
        {
            if (tries > 500)
                throw new TimeoutException($"The first board said [{boards.Boards[0].DateText}], never [{date}].");

            await Task.Delay(10, TestContext.Current.CancellationToken);
        }
    }

    // "I still want to be able to see which hardware I did select" (owner request, 2026-12-11) -
    // under the board's name, also for a board listed under the row above, with no hardware name
    // of its own.
    [Fact]
    public async Task A_board_opens_under_its_hardwares_name_and_its_own()
    {
        using BoardListViewModel boards = await this.OpenCommodore64Async();

        await boards.Boards[1].OpenCommand.ExecuteAsync(null);

        BoardViewModel board = Assert.IsType<BoardViewModel>(this.navigator.Pages.Last());
        Assert.Equal("250469 (short board)", board.Title);
        Assert.Equal("Commodore 64", board.Subtitle);
    }

    // The pages under the board say which board they are on, as the lists named it - not as the
    // board's own file does ("250407").
    [Fact]
    public async Task A_boards_schematics_say_the_board_they_are_on_as_the_lists_named_it()
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());
        using BoardListViewModel boards = await this.OpenCommodore64Async();
        await boards.Boards[0].OpenCommand.ExecuteAsync(null);
        using BoardViewModel board = Assert.IsType<BoardViewModel>(this.navigator.Pages.Last());
        await board.LoadCommand.ExecuteAsync(null);

        await board.Schematics[0].OpenCommand.ExecuteAsync(null);

        using SchematicViewModel schematic = Assert.IsType<SchematicViewModel>(this.navigator.Pages.Last());
        Assert.Equal("Board layout", schematic.Title);
        Assert.Equal("Commodore 64 | 250407 (long board)", schematic.Subtitle);
    }

    // *** THE BOARD PAGE SAID "LOADING..." UNTIL ITS LAST THUMBNAIL CAME (2026-12-11). *** On a
    // slow connection the strip sat over the list all that time, and the list jumped up under the
    // finger when it went. The page is loaded once its list shows; each thumbnail says its own.
    [Fact]
    public async Task A_board_is_loaded_once_its_list_shows_and_its_thumbnails_come_behind_it()
    {
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), Fixtures.BoardJson());
        this.server.Put(DataTree.StoredFilePath(Fixtures.ImageSha256, "x.png"), Fixtures.ImageBytes);
        using BoardListViewModel boards = await this.OpenCommodore64Async();
        await boards.Boards[0].OpenCommand.ExecuteAsync(null);
        using BoardViewModel board = Assert.IsType<BoardViewModel>(this.navigator.Pages.Last());
        this.server.FilesGate = new TaskCompletionSource();

        await board.LoadCommand.ExecuteAsync(null).WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.False(board.IsLoading);
        Assert.Equal(2, board.Schematics.Count);
        Assert.All(board.Schematics, schematic => Assert.True(schematic.IsLoading));

        var last = new TaskCompletionSource();
        board.Schematics[^1].PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(SchematicItem.IsLoading))
                last.TrySetResult();
        };

        this.server.FilesGate.SetResult();
        await last.Task.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);
    }

    // Usage statistics: a board counts as viewed once its page has been open ten seconds with
    // its file shown - once for the page, however often it is loaded again.
    [Fact]
    public async Task A_board_counts_as_viewed_once_its_page_has_been_open_ten_seconds()
    {
        this.server.Put(DataTree.BoardFilePath(BoardListViewModelTests.ShortBoard), Fixtures.BoardJson());
        using var usage = new UsageServer();
        using BoardListViewModel boards = await this.OpenCommodore64Async(usage.Reporter(new PhoneSettings()));
        await boards.Boards[1].OpenCommand.ExecuteAsync(null);
        using BoardViewModel board = Assert.IsType<BoardViewModel>(this.navigator.Pages.Last());

        await board.LoadCommand.ExecuteAsync(null);
        await board.LoadCommand.ExecuteAsync(null);
        Assert.Equal(1, usage.Waits.Pending(UsageContract.MinimumTimeOnScreen));

        usage.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Waits.Until(() => usage.Waits.Pending(UsageReporter.SendDelay) == 1);
        usage.Waits.Pass(UsageReporter.SendDelay);
        await Waits.Until(() => usage.Posts.Count == 1);

        using var report = System.Text.Json.JsonDocument.Parse(usage.Posts[0].Body);
        Assert.Equal(
            BoardListViewModelTests.ShortBoard,
            Assert.Single(report.RootElement.GetProperty("views").EnumerateArray()).GetProperty("boardId").GetString());
    }

    [Fact]
    public async Task A_board_page_closed_within_ten_seconds_counts_no_view()
    {
        this.server.Put(DataTree.BoardFilePath(BoardListViewModelTests.ShortBoard), Fixtures.BoardJson());
        using var usage = new UsageServer();
        UsageReporter reporter = usage.Reporter(new PhoneSettings());
        using BoardListViewModel boards = await this.OpenCommodore64Async(reporter);
        await boards.Boards[1].OpenCommand.ExecuteAsync(null);
        BoardViewModel board = Assert.IsType<BoardViewModel>(this.navigator.Pages.Last());
        await board.LoadCommand.ExecuteAsync(null);

        board.Dispose();
        usage.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.False(reporter.HasWaiting);
        Assert.Equal(0, usage.Waits.Pending(UsageReporter.SendDelay));
    }

    private async Task<BoardListViewModel> OpenCommodore64Async(UsageReporter? usage = null)
    {
        var settings = new PhoneSettings();
        using var hardware = new HardwareListViewModel(this.server.ClientCachingIn(this.cache.Path), this.navigator, settings, new FeedbackServer().Sender(), usage ?? UsageServer.Off(settings));
        await hardware.LoadCommand.ExecuteAsync(null);
        await hardware.Hardware.Single(h => h.Name == "Commodore 64").OpenCommand.ExecuteAsync(null);

        return Assert.IsType<BoardListViewModel>(this.navigator.Pages.Last());
    }
}
