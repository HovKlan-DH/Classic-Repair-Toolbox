using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class HardwareListViewModelTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = new();
    private readonly RecordingNavigator navigator = new();
    private readonly HardwareListViewModel page;

    public HardwareListViewModelTests()
    {
        this.server.Put(DataTree.MainFilePath, Fixtures.MainJson(), "\"v1\"");
        this.page = new HardwareListViewModel(this.server.ClientCachingIn(this.cache.Path), this.navigator, new PhoneSettings(), new FeedbackServer().Sender(), UsageServer.Off(new PhoneSettings()));
    }

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    [Fact]
    public async Task The_first_page_lists_each_hardware_with_its_boards()
    {
        await this.page.LoadCommand.ExecuteAsync(null);

        Assert.Equal(["Commodore 64", "ZX Spectrum 16K/48K"], this.page.Hardware.Select(h => h.Name));
        Assert.Equal(["2 boards", "1 board"], this.page.Hardware.Select(h => h.Summary));
        Assert.Null(this.page.Problem);
        Assert.Null(this.page.Notice);
        Assert.False(this.page.IsLoading);
    }

    [Fact]
    public async Task Tapping_a_hardware_opens_its_boards()
    {
        await this.page.LoadCommand.ExecuteAsync(null);

        await this.page.Hardware[0].OpenCommand.ExecuteAsync(null);

        BoardListViewModel boards = Assert.IsType<BoardListViewModel>(Assert.Single(this.navigator.Pages));
        Assert.Equal("Commodore 64", boards.Title);
        Assert.Equal(["250407 (long board)", "250469 (short board)"], boards.Boards.Select(b => b.Name));
    }

    // Settings, the feedback and About, each a page further in from the first page (owner
    // requests, 2026-12-14: the feedback a page as About is, not a sheet; 2026-12-15: About and the
    // feedback moved here from Settings).
    [Fact]
    public async Task Settings_About_and_Send_feedback_open_their_pages()
    {
        await this.page.OpenSettingsCommand.ExecuteAsync(null);
        await this.page.OpenAboutCommand.ExecuteAsync(null);
        await this.page.OpenFeedbackCommand.ExecuteAsync(null);

        Assert.Collection(
            this.navigator.Pages,
            page => Assert.IsType<SettingsViewModel>(page),
            page => Assert.IsType<AboutViewModel>(page),
            page => Assert.IsType<FeedbackViewModel>(page));
    }

    [Fact]
    public async Task Offline_the_saved_list_is_shown_with_a_notice()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        this.server.Offline = true;

        await this.page.LoadCommand.ExecuteAsync(null);

        Assert.Equal(2, this.page.Hardware.Count);
        Assert.Equal(PageViewModel.NoConnectionNotice, this.page.Notice);
    }

    // On mobile data with Settings' "Download over Wi-Fi only": the saved list, saying why.
    [Fact]
    public async Task Updates_waiting_for_wifi_show_the_saved_list_with_a_notice()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        var client = new DataClient(new HttpClient(this.server), FakeServer.Root, this.cache.Path) { UpdatesWait = () => true };
        var waiting = new HardwareListViewModel(client, this.navigator, new PhoneSettings(), new FeedbackServer().Sender(), UsageServer.Off(new PhoneSettings()));

        await waiting.LoadCommand.ExecuteAsync(null);

        Assert.Equal(2, waiting.Hardware.Count);
        Assert.Equal(PageViewModel.UpdatesWaitForWifiNotice, waiting.Notice);
    }

    // Asked for again - the app back on the screen, or the list pulled down (2026-12-13): a
    // hardware published since the list was read shows.
    [Fact]
    public async Task A_refresh_shows_a_hardware_published_since()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        this.server.Put(DataTree.MainFilePath, Fixtures.MainJsonWithVic20(), "\"v2\"");

        await this.page.RefreshAsync();

        Assert.Equal(["VIC-20", "Commodore 64", "ZX Spectrum 16K/48K"], this.page.Hardware.Select(h => h.Name));
        Assert.Equal("\"v1\"", this.server.Requests[^1].IfNoneMatch);
        Assert.Null(this.page.Notice);
    }

    // Nothing changed: the server says so, and the rows stay the buttons they were - made anew,
    // a refresh as the app comes back would take the row a finger is on.
    [Fact]
    public async Task A_refresh_with_nothing_changed_keeps_the_rows_as_they_are()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        HardwareItem first = this.page.Hardware[0];
        var changes = 0;
        this.page.Hardware.CollectionChanged += (_, _) => changes++;

        await this.page.RefreshAsync();

        Assert.Same(first, this.page.Hardware[0]);
        Assert.Equal(0, changes);
        Assert.Equal(2, this.server.Requests.Count);
    }

    // A refresh changes what the page shows without the loading strip coming and going over it.
    [Fact]
    public async Task A_refresh_shows_no_loading_and_two_at_once_are_one()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        this.server.Gate = new TaskCompletionSource();

        Task first = this.page.RefreshAsync();
        Task second = this.page.RefreshAsync();

        Assert.False(this.page.IsLoading);
        Assert.Same(first, second);
        this.server.Gate.SetResult();
        await first;
        Assert.Equal(2, this.server.Requests.Count);
    }

    // The first load still waiting on a slow line when the app comes back to the screen: the
    // refresh fills the list, and the first load failing after it does not put "Try again" over
    // that list - the one started last says how it went.
    [Fact]
    public async Task A_load_failing_after_a_newer_refresh_filled_the_list_says_nothing()
    {
        var slow = new TaskCompletionSource();
        this.server.Gate = slow;
        Task loading = this.page.LoadCommand.ExecuteAsync(null);
        await HardwareListViewModelTests.Until(() => this.server.Requests.Count == 1);

        this.server.Gate = null;
        await this.page.RefreshAsync();
        Assert.Equal(2, this.page.Hardware.Count);

        this.server.Offline = true;
        slow.SetResult();
        await loading.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.Null(this.page.Problem);
        Assert.Equal(2, this.page.Hardware.Count);
    }

    // The same, with the older load ending in the saved copy rather than failing: what the newer
    // refresh showed stays, without "No connection" put over it - nor the older load's loading
    // strip while it still waits (code review, 2026-12-15).
    [Fact]
    public async Task A_load_ending_offline_after_a_newer_refresh_showed_the_list_changes_nothing()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        var slow = new TaskCompletionSource();
        this.server.Gate = slow;
        Task loading = this.page.LoadCommand.ExecuteAsync(null);
        await HardwareListViewModelTests.Until(() => this.server.Requests.Count == 2);

        this.server.Gate = null;
        this.server.Put(DataTree.MainFilePath, Fixtures.MainJsonWithVic20(), "\"v2\"");
        await this.page.RefreshAsync();
        Assert.Equal(3, this.page.Hardware.Count);
        Assert.False(this.page.IsLoading);

        this.server.Offline = true;
        slow.SetResult();
        await loading.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.Null(this.page.Notice);
        Assert.Null(this.page.Problem);
        Assert.Equal(3, this.page.Hardware.Count);
    }

    // The other way round: the refresh failing first, and the slow first load then bringing the
    // list - shown without the refresh's "Try again" over it (code review, 2026-12-15).
    [Fact]
    public async Task A_load_bringing_the_list_after_a_newer_refresh_failed_clears_its_problem()
    {
        var slow = new TaskCompletionSource();
        this.server.Gate = slow;
        Task loading = this.page.LoadCommand.ExecuteAsync(null);
        await HardwareListViewModelTests.Until(() => this.server.Requests.Count == 1);

        this.server.Gate = null;
        this.server.Offline = true;
        await this.page.RefreshAsync();
        Assert.NotNull(this.page.Problem);

        this.server.Offline = false;
        slow.SetResult();
        await loading.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);

        Assert.Equal(2, this.page.Hardware.Count);
        Assert.Null(this.page.Problem);
    }

    private static async Task Until(Func<bool> condition)
    {
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(TestContext.Current.CancellationToken);
        stop.CancelAfter(TimeSpan.FromSeconds(10));

        while (!condition())
            await Task.Delay(5, stop.Token);
    }

    // The app started without a connection, and came back to the screen with one: the list
    // shows, and the problem goes.
    [Fact]
    public async Task A_refresh_after_a_start_without_connection_shows_the_list()
    {
        this.server.Offline = true;
        await this.page.LoadCommand.ExecuteAsync(null);
        Assert.NotNull(this.page.Problem);
        this.server.Offline = false;

        await this.page.RefreshAsync();

        Assert.Null(this.page.Problem);
        Assert.Equal(2, this.page.Hardware.Count);
    }

    // A refresh without a connection keeps the list, saying it is the saved one.
    [Fact]
    public async Task A_refresh_without_connection_keeps_the_list_with_a_notice()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        HardwareItem first = this.page.Hardware[0];
        this.server.Offline = true;

        await this.page.RefreshAsync();

        Assert.Same(first, this.page.Hardware[0]);
        Assert.Equal(PageViewModel.NoConnectionNotice, this.page.Notice);
        Assert.Null(this.page.Problem);
    }

    [Fact]
    public async Task Offline_with_nothing_saved_says_what_to_do_and_can_try_again()
    {
        this.server.Offline = true;

        await this.page.LoadCommand.ExecuteAsync(null);
        Assert.Equal("Could not reach classic-repair-toolbox.dk. Check the connection, and try again.", this.page.Problem);

        this.server.Offline = false;
        await this.page.LoadCommand.ExecuteAsync(null);
        Assert.Null(this.page.Problem);
        Assert.Equal(2, this.page.Hardware.Count);
    }

    // *** A SERVER ERROR SENT THE USER TO CHECK A CONNECTION THAT WORKED (2026-12-11). *** The
    // server answered, with an error: said as such.
    [Fact]
    public async Task A_server_answering_with_an_error_says_so_not_the_connection()
    {
        this.server.FailWith = System.Net.HttpStatusCode.InternalServerError;

        await this.page.LoadCommand.ExecuteAsync(null);

        Assert.Equal("classic-repair-toolbox.dk answered with an error (500). Try again later.", this.page.Problem);
    }

    // *** THE SAVED LIST SAID "NO CONNECTION" WHEN THE SERVER ANSWERED WITH AN ERROR (2026-12-11). ***
    [Fact]
    public async Task A_server_answering_with_an_error_shows_the_saved_list_saying_so_not_the_connection()
    {
        await this.page.LoadCommand.ExecuteAsync(null);
        this.server.FailWith = System.Net.HttpStatusCode.InternalServerError;

        await this.page.LoadCommand.ExecuteAsync(null);

        Assert.Equal(2, this.page.Hardware.Count);
        Assert.Equal(PageViewModel.ServerFailingNotice, this.page.Notice);
    }

    // A file "Delete downloaded data" took as it was read: "Try again", without the phone's own
    // path in it (code review, 2026-12-15).
    [Fact]
    public void A_saved_file_gone_as_it_was_read_says_try_again_without_its_path()
    {
        const string Path = "/private/var/mobile/Containers/Data/Application/Library/Caches/CRT-Mobile/main.json";

        foreach (Exception gone in (Exception[])[new FileNotFoundException($"Could not find file '{Path}'."), new DirectoryNotFoundException($"Could not find a part of the path '{Path}'.")])
            Assert.Equal("The data saved on this device changed while it was read. Try again.", PageViewModel.ProblemWith(gone));
    }
}
