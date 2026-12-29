using System.Globalization;
using System.Net;
using System.Text.Json;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.Data;

// The desktop CRT's launch check-in and board views, sent from the phone (UsageReporter) as the
// desktop sends them - its CRT.Data/CheckInContract and BoardViewContract - unless turned off.
public sealed class UsageReporterTests : IDisposable
{
    private const string Board = "Commodore/C64/250407";

    private readonly TempFolder folder = new();
    private readonly UsageServer server = new();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.folder.Dispose();
    }

    private string Outbox => Path.Combine(this.folder.Path, "board-views.json");

    private string SettingsFile => Path.Combine(this.folder.Path, "settings.json");

    // The settings as a start reads them from their file - what the day number needs to be kept.
    private PhoneSettings Settings() => PhoneSettings.Load(this.SettingsFile);

    [Fact]
    public void The_live_addresses_are_the_desktops()
    {
        Assert.Equal("https://classic-repair-toolbox.dk/api/usage/check-in", new Uri(UsageContract.LiveServer, UsageContract.CheckInPath).AbsoluteUri);
        Assert.Equal("https://classic-repair-toolbox.dk/api/usage/board-views", new Uri(UsageContract.LiveServer, UsageContract.BoardViewsPath).AbsoluteUri);
    }

    // The form every desktop CRT has always sent, with the version as the User-Agent.
    [Fact]
    public async Task The_check_in_is_the_desktops_form_with_the_version_as_its_User_Agent()
    {
        await this.server.Reporter(this.settings).CheckInAsync();

        (Uri address, string? userAgent, string? type, string body) = Assert.Single(this.server.Posts);
        Assert.Equal("https://usage.example/api/usage/check-in", address.AbsoluteUri);
        Assert.Equal("CRT iPhone 1.0.0-test", userAgent);
        Assert.Equal("application/x-www-form-urlencoded", type);
        Assert.Equal("control=CRT&osHighlevel=iOS&osVersion=iOS+26.2&cpu=ARM+64-bit", body);
    }

    // The desktop CRT 4.1's day number, after the four fields every CRT has always sent - a new one
    // each day, and none when the settings have no file to keep it in (the test above).
    [Fact]
    public async Task The_check_in_sends_the_days_number_last()
    {
        PhoneSettings kept = this.Settings();

        await this.server.Reporter(kept).CheckInAsync();

        string body = Assert.Single(this.server.Posts).Body;
        Assert.Matches("^control=CRT&osHighlevel=iOS&osVersion=iOS\\+26.2&cpu=ARM\\+64-bit&dayNumber=[0-9a-f]{32}$", body);
    }

    // At most one check-in a day, as the desktop CRT 4.1: the server keeps no address, so a check-in
    // a day is what counts a phone in use that day. The next day sends one again, with a new number.
    [Fact]
    public async Task One_check_in_a_day_and_the_next_day_another_with_a_new_number()
    {
        PhoneSettings kept = this.Settings();
        UsageReporter usage = this.server.Reporter(kept);

        await usage.CheckInAsync();
        await usage.CheckInAsync();
        await this.server.Reporter(this.Settings()).CheckInAsync();   // the app started again
        Assert.Single(this.server.Posts);

        this.server.Now += TimeSpan.FromDays(1);
        await this.server.Reporter(this.Settings()).CheckInAsync();

        List<string> numbers = this.server.Posts.Select(post => UsageReporterTests.DayNumber(post.Body)).ToList();
        Assert.Equal(2, numbers.Count);
        Assert.NotEqual(numbers[0], numbers[1]);
    }

    // The day is the server's, Danish time: 23:30 UTC on 12 December is already the 13th there, so
    // a check-in at 22:30 and one at 23:30 are two days - and 23:30 and 00:10 are one.
    [Fact]
    public async Task The_day_is_the_servers_in_Denmark_not_the_phones()
    {
        this.server.Now = new DateTimeOffset(2026, 12, 12, 22, 30, 0, TimeSpan.Zero);
        await this.server.Reporter(this.Settings()).CheckInAsync();

        this.server.Now = new DateTimeOffset(2026, 12, 12, 23, 30, 0, TimeSpan.Zero);
        await this.server.Reporter(this.Settings()).CheckInAsync();

        this.server.Now = new DateTimeOffset(2026, 12, 13, 0, 10, 0, TimeSpan.Zero);
        await this.server.Reporter(this.Settings()).CheckInAsync();

        Assert.Equal(2, this.server.Posts.Count);
    }

    // A check-in with no answer - no network, a server fault - is sent again at the next start with
    // the SAME number, so the server counts it once; once answered, the number is let go of.
    [Fact]
    public async Task A_check_in_not_answered_is_sent_again_with_the_same_number_which_goes_once_answered()
    {
        this.server.Offline = true;
        await this.server.Reporter(this.Settings()).CheckInAsync();

        this.server.Offline = false;
        this.server.Status = HttpStatusCode.ServiceUnavailable;
        await this.server.Reporter(this.Settings()).CheckInAsync();

        this.server.Status = HttpStatusCode.OK;
        await this.server.Reporter(this.Settings()).CheckInAsync();
        await this.server.Reporter(this.Settings()).CheckInAsync();

        List<string> numbers = this.server.Posts.Select(post => UsageReporterTests.DayNumber(post.Body)).ToList();
        Assert.Equal(2, numbers.Count);
        Assert.Equal(numbers[0], numbers[1]);
        Assert.DoesNotContain("checkInDayNumber", File.ReadAllText(this.SettingsFile), StringComparison.Ordinal);
        Assert.Contains("\"lastCheckInDay\":\"2026-12-11\"", File.ReadAllText(this.SettingsFile), StringComparison.Ordinal);
    }

    // A check-in the server refuses is done for the day - sent again it would be refused again,
    // every quarter hour; one with no answer, or "not now", is tried again.
    [Theory]
    [InlineData(HttpStatusCode.BadRequest, 1)]
    [InlineData(HttpStatusCode.UnsupportedMediaType, 1)]
    [InlineData(HttpStatusCode.TooManyRequests, 2)]
    [InlineData(HttpStatusCode.InternalServerError, 2)]
    [InlineData(HttpStatusCode.NotFound, 2)]
    public async Task A_check_in_refused_is_done_for_the_day_and_one_not_answered_is_not(HttpStatusCode answer, int sent)
    {
        this.server.Status = answer;
        UsageReporter usage = this.server.Reporter(this.Settings());

        await usage.CheckInAsync();
        await usage.CheckInAsync();

        Assert.Equal(sent, this.server.Posts.Count);
    }

    // The server takes a version only with "CRT " in it and nothing but letters, digits and
    // " ,.#()*[]!:/-" (its CheckInRules.VersionFrom), at most 100 characters.
    [Fact]
    public void The_phones_version_is_one_the_server_takes()
    {
        UsageMachine machine = UsageMachine.Of("1.0.0-alpha.1");

        Assert.Equal("CRT phone preview 1.0.0-alpha.1", machine.Version);
        Assert.Matches("^[A-Za-z0-9 ,.#()*\\[\\]!:/-]{1,100}$", machine.Version);
        Assert.Matches("^[A-Za-z0-9 ,.#()*\\[\\]!:/-]{1,100}$", "CRT iPhone 1.0.0-alpha.1");
        Assert.Matches("^[A-Za-z0-9 ,.#()*\\[\\]!:/-]{1,100}$", "CRT iPad 1.1.0");
        Assert.Equal(OperatingSystem.IsMacOS() ? "macOS" : OperatingSystem.IsWindows() ? "Windows" : "Linux", machine.OsHighlevel);
        Assert.False(string.IsNullOrWhiteSpace(machine.OsVersion));
    }

    // From version 1.1.0 the app runs on the iPad too, which the statistics tell from an iPhone by
    // the model code iOS gives - or iOS's own word for it, where uname gave none (IosDevice).
    [Theory]
    [InlineData("iPad14,9", "iPad")]
    [InlineData("iPad", "iPad")]
    [InlineData("iPhone14,4", "iPhone")]
    [InlineData("iPhone", "iPhone")]
    [InlineData(null, "iPhone")]
    public void An_ipad_is_counted_as_an_ipad_and_every_other_apple_device_as_an_iphone(string? modelCode, string kind)
    {
        Assert.Equal(kind, UsageMachine.AppleKind(modelCode));
    }

    // Ten seconds on screen counts a view; a minute later it goes as the desktop's report.
    [Fact]
    public async Task A_board_on_screen_ten_seconds_is_sent_a_minute_later_as_the_desktops_report()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);

        usage.BoardOnScreen(UsageReporterTests.Board, CancellationToken.None);
        Assert.Equal(1, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
        Assert.False(usage.HasWaiting);

        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.SendDelay) == 1);
        Assert.True(usage.HasWaiting);
        Assert.Empty(this.server.Posts);

        this.server.Waits.Pass(UsageReporter.SendDelay);
        await Waits.Until(() => this.server.Posts.Count == 1 && !usage.HasWaiting);

        (Uri address, string? userAgent, string? type, string body) = Assert.Single(this.server.Posts);
        Assert.Equal("https://usage.example/api/usage/board-views", address.AbsoluteUri);
        Assert.Equal("CRT iPhone 1.0.0-test", userAgent);
        Assert.Equal("application/json", type);

        using JsonDocument report = JsonDocument.Parse(body);
        JsonElement root = report.RootElement;
        Assert.Matches("^[0-9a-f]{32}$", root.GetProperty("batchId").GetString());
        Assert.Equal("CRT iPhone 1.0.0-test", root.GetProperty("version").GetString());
        Assert.Equal("iOS", root.GetProperty("osHighlevel").GetString());
        Assert.Equal("iOS 26.2", root.GetProperty("osVersion").GetString());
        Assert.Equal("ARM 64-bit", root.GetProperty("cpu").GetString());
        JsonElement view = Assert.Single(root.GetProperty("views").EnumerateArray());
        Assert.Equal(UsageReporterTests.Board, view.GetProperty("boardId").GetString());
        Assert.Equal(this.server.Now, view.GetProperty("viewedUtc").GetDateTimeOffset());
        Assert.False(view.GetProperty("fromBeta").GetBoolean());
        Assert.Equal(
            ["batchId", "version", "osHighlevel", "osVersion", "cpu", "views"],
            root.EnumerateObject().Select(property => property.Name));
    }

    [Fact]
    public async Task A_board_closed_within_ten_seconds_counts_nothing()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        using var closing = new CancellationTokenSource();

        usage.BoardOnScreen(UsageReporterTests.Board, closing.Token);
        await closing.CancelAsync();
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.False(usage.HasWaiting);
        Assert.Equal(0, this.server.Waits.Pending(UsageReporter.SendDelay));
        Assert.False(File.Exists(this.Outbox));
    }

    // BoardViewContract.DeliveryFor: done when accepted or when the report itself is refused;
    // kept for anything else - no answer (0), a server without the route, too many, a fault.
    [Theory]
    [InlineData(200, true)]
    [InlineData(204, true)]
    [InlineData(299, true)]
    [InlineData(300, false)]
    [InlineData(400, true)]
    [InlineData(413, true)]
    [InlineData(415, true)]
    [InlineData(422, true)]
    [InlineData(0, false)]
    [InlineData(401, false)]
    [InlineData(404, false)]
    [InlineData(429, false)]
    [InlineData(500, false)]
    [InlineData(503, false)]
    public void A_report_is_done_with_as_the_desktop_says(int status, bool done)
    {
        Assert.Equal(done, UsageContract.IsDone(status));
    }

    // Sent again UNCHANGED until answered - the same batch id - so the server counts it once.
    [Fact]
    public async Task A_report_not_answered_is_sent_again_unchanged_until_it_is()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, UsageReporterTests.Board);
        await this.CountAsync(usage, "Commodore/C64/250469");

        this.server.Offline = true;
        await usage.SendWaitingAsync();
        Assert.Empty(this.server.Posts);

        this.server.Offline = false;
        this.server.Status = HttpStatusCode.InternalServerError;
        await usage.SendWaitingAsync();
        this.server.Status = HttpStatusCode.OK;
        await usage.SendWaitingAsync();
        await usage.SendWaitingAsync();

        List<string> bodies = this.server.Posts.Select(post => post.Body).ToList();
        Assert.Equal(2, bodies.Count);
        Assert.Equal(bodies[0], bodies[1]);
        Assert.Equal(2, UsageReporterTests.Views(bodies[0]).Count);
        Assert.False(usage.HasWaiting);
    }

    // A report the server refuses is let go: sent again it would be refused again, and every
    // view behind it would wait.
    [Fact]
    public async Task A_report_refused_is_let_go()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, UsageReporterTests.Board);

        this.server.Status = HttpStatusCode.BadRequest;
        await usage.SendWaitingAsync();

        Assert.Single(this.server.Posts);
        Assert.False(usage.HasWaiting);
    }

    // The report being sent waits in its file: an app closed before it was answered sends it at
    // its next start as it was - the same batch, so the server counts it once.
    [Fact]
    public async Task A_report_unanswered_when_the_app_closed_is_sent_unchanged_at_the_next_start()
    {
        UsageReporter first = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(first, UsageReporterTests.Board);
        this.server.Status = HttpStatusCode.ServiceUnavailable;
        await first.SendWaitingAsync();

        this.server.Status = HttpStatusCode.OK;
        UsageReporter next = this.server.Reporter(this.settings, this.Outbox);
        Assert.True(next.HasWaiting);
        await next.SendWaitingAsync();

        List<string> bodies = this.server.Posts.Select(post => post.Body).ToList();
        Assert.Equal(2, bodies.Count);
        Assert.Equal(bodies[0], bodies[1]);
        Assert.False(next.HasWaiting);
        Assert.False(this.server.Reporter(this.settings, this.Outbox).HasWaiting);
    }

    // At the start: the check-in, then what still waits - and, while the app runs, both are tried
    // again: two minutes after a check-in that got no answer (here the start found no network), then
    // every quarter of an hour.
    [Fact]
    public async Task The_start_checks_in_sends_what_waits_and_tries_both_again()
    {
        UsageReporter earlier = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(earlier, UsageReporterTests.Board);

        this.server.Offline = true;
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        usage.Start();
        usage.Start();
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.CheckInRetry) == 1);
        Assert.Empty(this.server.Posts);

        this.server.Offline = false;
        this.server.Waits.Pass(UsageReporter.CheckInRetry);
        await Waits.Until(() => this.server.Posts.Count == 2 && !usage.HasWaiting);
        Assert.Equal(["/api/usage/check-in", "/api/usage/board-views"], this.server.Posts.Select(post => post.Address.AbsolutePath));

        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        this.server.Waits.Pass(UsageReporter.RetryInterval);
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.Equal(2, this.server.Posts.Count);   // checked in today, and nothing waited, so nothing was asked
    }

    // A check-in the server answered "not now" waits the quarter hour, not the two minutes.
    [Fact]
    public async Task A_check_in_told_not_now_waits_the_quarter_hour()
    {
        this.server.Status = HttpStatusCode.TooManyRequests;
        this.server.Reporter(this.settings).Start();

        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.Equal(0, this.server.Waits.Pending(UsageReporter.CheckInRetry));
    }

    // Turned back on in Settings, today's check-in goes at once, not at the next quarter hour.
    [Fact]
    public async Task Turned_back_on_it_checks_in_at_once()
    {
        PhoneSettings kept = this.Settings();
        kept.SendUsage = false;
        UsageReporter usage = this.server.Reporter(kept);
        usage.Start();
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.Empty(this.server.Posts);

        kept.SendUsage = true;
        usage.Apply();

        await Waits.Until(() => this.server.Posts.Count == 1);
        Assert.Equal("/api/usage/check-in", this.server.Posts[0].Address.AbsolutePath);
    }

    // A send under way when the switch is turned off writes no file again as its answer comes: the
    // views deleted stay deleted.
    [Fact]
    public async Task A_send_under_way_as_it_is_turned_off_brings_back_no_views()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, UsageReporterTests.Board);

        this.server.Gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task send = usage.SendWaitingAsync();
        await Waits.Until(() => this.server.Posts.Count == 1);

        this.settings.SendUsage = false;
        usage.Apply();
        Assert.False(File.Exists(this.Outbox));

        this.server.Gate.SetResult();
        await send;

        Assert.False(File.Exists(this.Outbox));
        Assert.False(usage.HasWaiting);
    }

    // One send at a time: a second, asked for while one is under way, sends nothing - the report
    // being sent would otherwise go twice.
    [Fact]
    public async Task A_send_asked_for_while_one_is_under_way_sends_nothing_more()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, UsageReporterTests.Board);

        this.server.Gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        Task first = usage.SendWaitingAsync();
        await Waits.Until(() => this.server.Posts.Count == 1);

        Task second = usage.SendWaitingAsync();
        await Task.Delay(100, TestContext.Current.CancellationToken);
        Assert.Single(this.server.Posts);

        this.server.Gate.SetResult();
        await Task.WhenAll(first, second);

        Assert.Single(this.server.Posts);
        Assert.False(usage.HasWaiting);
    }

    // A long backlog goes ten reports of 200 at a time (UsageReporter.MaxReportsPerSend); what is
    // left waits for the next send, and the file keeps no report the server has answered.
    [Fact]
    public async Task One_send_goes_at_most_ten_reports_and_the_file_keeps_none_answered()
    {
        var outbox = new BoardViewOutbox();

        for (int i = 0; i <= 10 * UsageContract.MaxViewsPerReport; i++)
            outbox.Add(new BoardView { BoardId = $"board {i}", ViewedUtc = this.server.Now });

        File.WriteAllText(this.Outbox, outbox.ToJson());
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);

        await usage.SendWaitingAsync();

        Assert.Equal(10, this.server.Posts.Count);
        BoardViewOutbox left = BoardViewOutbox.FromJson(File.ReadAllText(this.Outbox));
        Assert.Null(left.Sending);
        Assert.Equal(["board 2000"], left.Waiting.Select(view => view.BoardId));
    }

    // Once a send is done, the next view counted goes a minute later too.
    [Fact]
    public async Task A_view_counted_after_a_send_goes_a_minute_later_too()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, "Commodore/C64/250407");
        this.server.Waits.Pass(UsageReporter.SendDelay);
        await Waits.Until(() => this.server.Posts.Count == 1 && !usage.HasWaiting);

        await this.CountAsync(usage, "Commodore/C64/250425");
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.SendDelay) == 1);
        this.server.Waits.Pass(UsageReporter.SendDelay);

        await Waits.Until(() => this.server.Posts.Count == 2);
        Assert.Contains("250425", this.server.Posts[1].Body, StringComparison.Ordinal);
    }

    // On a phone where the folder for it is not made yet, the first view counted makes it.
    [Fact]
    public async Task The_first_view_counted_makes_the_folder_its_file_goes_in()
    {
        string outbox = Path.Combine(this.folder.Path, "not made yet", "board-views.json");
        UsageReporter usage = this.server.Reporter(this.settings, outbox);

        usage.BoardOnScreen(UsageReporterTests.Board, CancellationToken.None);
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);

        await Waits.Until(() => File.Exists(outbox));
    }

    [Fact]
    public void A_board_with_no_id_counts_nothing()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);

        usage.BoardOnScreen("  ", CancellationToken.None);

        Assert.Equal(0, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
    }

    // The machine the app runs on, in the desktop's words for its processor.
    [Fact]
    public void This_machine_is_described_in_the_desktops_words()
    {
        UsageMachine machine = UsageMachine.Of("1.0.0");

        Assert.Contains(machine.Cpu, new[] { "64-bit", "32-bit", "ARM 64-bit", "ARM 32-bit" });
        Assert.Equal("CRT phone preview 1.0.0", machine.Version);
    }

    // *** AN ANDROID PHONE WAS COUNTED ON DAYS NOBODY OPENED THE APP (code review, 2026-12-29). *** An
    // app off the screen can run on there: it checks in for no day until it is on the screen again,
    // and then at once. Told twice that it is, it still asks once.
    [Fact]
    public async Task Off_the_screen_it_checks_in_for_no_day_and_back_on_it_at_once()
    {
        UsageReporter usage = this.server.Reporter(this.Settings());
        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 1 && this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);

        usage.Stop();
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 0);
        this.server.Now += TimeSpan.FromDays(1);
        this.server.Waits.Pass(UsageReporter.RetryInterval);
        await Task.Delay(50, TestContext.Current.CancellationToken);
        Assert.Single(this.server.Posts);

        usage.Start();
        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 2 && this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.NotEqual(UsageReporterTests.DayNumber(this.server.Posts[0].Body), UsageReporterTests.DayNumber(this.server.Posts[1].Body));
    }

    // Left while the check-in is still on its way: once that is answered, nothing goes on.
    [Fact]
    public async Task Left_while_it_checks_in_it_goes_no_further()
    {
        this.server.Gate = new TaskCompletionSource();
        UsageReporter usage = this.server.Reporter(this.Settings());
        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 1);

        usage.Stop();
        this.server.Gate.SetResult();
        await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.Equal(0, this.server.Waits.Pending(UsageReporter.RetryInterval));
        Assert.Single(this.server.Posts);
    }

    // *** A BOARD LEFT AFTER THREE SECONDS COUNTED AS LOOKED AT FOR TEN (code review, 2026-12-29). ***
    // An Android app runs on off the screen, and so did the ten seconds. They begin again as the app
    // comes back to the board, which then counts once.
    [Fact]
    public async Task A_board_the_app_was_left_on_counts_once_it_is_looked_at_ten_seconds_on_end()
    {
        UsageReporter usage = this.server.Reporter(this.Settings(), this.Outbox);
        usage.Start();
        usage.BoardOnScreen(UsageReporterTests.Board, CancellationToken.None);

        usage.Stop();
        Assert.Equal(0, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);
        Assert.False(usage.HasWaiting);

        usage.Start();
        Assert.Equal(1, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Waits.Until(() => this.ViewsInFile() == 1);

        // Away once more: it goes with the return, and is not counted again.
        usage.Stop();
        usage.Start();
        Assert.Equal(0, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
        await Waits.Until(() => this.server.Posts.Count == 2 && !usage.HasWaiting);
        Assert.Equal([UsageReporterTests.Board], UsageReporterTests.Views(this.server.Posts[1].Body));
    }

    [Fact]
    public async Task A_board_whose_page_closed_while_the_app_was_away_counts_nothing()
    {
        UsageReporter usage = this.server.Reporter(this.Settings(), this.Outbox);
        using var closing = new CancellationTokenSource();
        usage.Start();
        usage.BoardOnScreen(UsageReporterTests.Board, closing.Token);

        usage.Stop();
        await closing.CancelAsync();
        usage.Start();
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.False(usage.HasWaiting);
        Assert.Equal(0, this.server.Waits.Pending(UsageReporter.SendDelay));
    }

    // A view counted, and the app left before its minute is up: it goes as the app comes back.
    [Fact]
    public async Task A_view_counted_just_before_the_app_was_left_goes_as_it_comes_back()
    {
        UsageReporter usage = this.server.Reporter(this.Settings(), this.Outbox);
        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 1);
        await this.CountAsync(usage, UsageReporterTests.Board);
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.SendDelay) == 1);

        usage.Stop();
        this.server.Waits.Pass(UsageReporter.SendDelay);
        await Task.Delay(50, TestContext.Current.CancellationToken);
        Assert.Single(this.server.Posts);

        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 2 && !usage.HasWaiting);
        Assert.Equal("/api/usage/board-views", this.server.Posts[1].Address.AbsolutePath);
    }

    // An Android phone's new screen says both that the app is back and what the settings are, each of
    // which checks in: one request, not two at once.
    [Fact]
    public async Task Asked_for_twice_at_once_one_check_in_goes()
    {
        this.server.Gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        UsageReporter usage = this.server.Reporter(this.Settings());

        usage.Start();
        usage.Apply();
        await Waits.Until(() => this.server.Posts.Count == 1);
        await Task.Delay(50, TestContext.Current.CancellationToken);
        Assert.Single(this.server.Posts);

        this.server.Gate.SetResult();
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.Single(this.server.Posts);
    }

    // iOS keeps an app suspended for days: one left running checks in again once the day changed,
    // at the next quarter-hour try, with that day's new number (owner request, 2026-12-12).
    [Fact]
    public async Task An_app_left_running_checks_in_again_when_the_day_changes()
    {
        UsageReporter usage = this.server.Reporter(this.Settings());
        usage.Start();
        await Waits.Until(() => this.server.Posts.Count == 1 && this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);

        this.server.Waits.Pass(UsageReporter.RetryInterval);
        await Waits.Until(() => this.server.Waits.Pending(UsageReporter.RetryInterval) == 1);
        Assert.Single(this.server.Posts);   // the same day

        this.server.Now += TimeSpan.FromDays(1);
        this.server.Waits.Pass(UsageReporter.RetryInterval);
        await Waits.Until(() => this.server.Posts.Count == 2);

        Assert.All(this.server.Posts, post => Assert.Equal("/api/usage/check-in", post.Address.AbsolutePath));
        Assert.NotEqual(UsageReporterTests.DayNumber(this.server.Posts[0].Body), UsageReporterTests.DayNumber(this.server.Posts[1].Body));
    }

    [Fact]
    public async Task The_start_checks_in_then_sends_what_waits()
    {
        UsageReporter earlier = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(earlier, UsageReporterTests.Board);

        this.server.Reporter(this.settings, this.Outbox).Start();
        await Waits.Until(() => this.server.Posts.Count == 2);

        Assert.Equal(["/api/usage/check-in", "/api/usage/board-views"], this.server.Posts.Select(post => post.Address.AbsolutePath));
    }

    // ###########################################################################################
    // A check-in counts for the server's day, Danish time (the desktop's CheckInContractTests): each
    // case a moment either side of a midnight in Denmark, in winter, in summer, and on both days the
    // clocks change (2026: 29 March and 25 October).
    // ###########################################################################################
    [Theory]
    [InlineData("2026-12-12T22:59:00Z", "2026-12-12")]
    [InlineData("2026-12-12T23:00:00Z", "2026-12-13")]
    [InlineData("2026-12-12T23:30:00Z", "2026-12-13")]
    [InlineData("2026-12-13T00:10:00Z", "2026-12-13")]
    [InlineData("2026-07-01T21:59:00Z", "2026-07-01")]
    [InlineData("2026-07-01T22:00:00Z", "2026-07-02")]
    [InlineData("2026-03-28T23:30:00Z", "2026-03-29")]
    [InlineData("2026-03-29T00:59:00Z", "2026-03-29")]
    [InlineData("2026-03-29T22:30:00Z", "2026-03-30")]
    [InlineData("2026-10-24T22:30:00Z", "2026-10-25")]
    [InlineData("2026-10-25T22:30:00Z", "2026-10-25")]
    [InlineData("2026-12-31T23:30:00Z", "2027-01-01")]
    public void A_check_in_counts_for_the_servers_day(string moment, string day)
    {
        Assert.Equal(day, UsageContract.DayOf(DateTimeOffset.Parse(moment, CultureInfo.InvariantCulture)));
    }

    // The rule worked out by hand must be Denmark's: every hour of three years held against the time
    // zone data of the machine the tests run on.
    [Fact]
    public void The_servers_day_is_the_day_in_Copenhagen_every_hour_of_three_years()
    {
        Assert.True(
            TimeZoneInfo.TryFindSystemTimeZoneById("Europe/Copenhagen", out TimeZoneInfo? copenhagen) ||
            TimeZoneInfo.TryFindSystemTimeZoneById("Romance Standard Time", out copenhagen));

        for (var moment = new DateTimeOffset(2025, 1, 1, 0, 30, 0, TimeSpan.Zero); moment.Year < 2028; moment = moment.AddHours(1))
        {
            string expected = TimeZoneInfo.ConvertTime(moment, copenhagen!).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            Assert.Equal(expected, UsageContract.DayOf(moment));
        }
    }

    // A day number is 32 lower-case hexadecimal digits, new every time - and only that is one.
    [Fact]
    public void A_new_day_number_is_32_lower_case_hex_digits_and_never_the_same()
    {
        var made = new HashSet<string>(StringComparer.Ordinal);

        for (int number = 0; number < 1000; number++)
        {
            string dayNumber = UsageContract.NewDayNumber();

            Assert.Equal(UsageContract.DayNumberLength, dayNumber.Length);
            Assert.True(UsageContract.IsDayNumber(dayNumber));
            Assert.True(made.Add(dayNumber));
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("0123456789abcdef")]
    [InlineData("0123456789abcdef0123456789abcdef0")]
    [InlineData("0123456789ABCDEF0123456789ABCDEF")]
    [InlineData("0123456789abcdef0123456789abcdeg")]
    [InlineData("0123456789abcdef 123456789abcdef")]
    public void Only_a_day_number_as_the_desktop_makes_one_is_one(string? value)
    {
        Assert.False(UsageContract.IsDayNumber(value));
        Assert.True(UsageContract.IsDayNumber("0123456789abcdef0123456789abcdef"));
    }

    // Turned off in Settings: what waits is deleted with its file, and nothing more is counted
    // or sent - the check-in neither.
    [Fact]
    public async Task Turned_off_it_deletes_what_waits_and_counts_and_sends_nothing()
    {
        UsageReporter usage = this.server.Reporter(this.settings, this.Outbox);
        await this.CountAsync(usage, UsageReporterTests.Board);
        Assert.True(File.Exists(this.Outbox));

        this.settings.SendUsage = false;
        usage.Apply();

        Assert.False(File.Exists(this.Outbox));
        Assert.False(usage.HasWaiting);

        usage.BoardOnScreen(UsageReporterTests.Board, CancellationToken.None);
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);
        await usage.CheckInAsync();
        await usage.SendWaitingAsync();

        Assert.False(usage.HasWaiting);
        Assert.False(File.Exists(this.Outbox));
        Assert.Empty(this.server.Posts);
    }

    // The desktop preview and Debug builds: no server, so nothing is counted, waited for or sent -
    // with the test's waits and clock, so a view that were counted would be seen (code review,
    // 2026-12-12: with the real ten seconds, the test could not fail).
    [Fact]
    public async Task Without_a_server_nothing_is_counted()
    {
        var usage = new UsageReporter(
            new HttpClient(this.server), server: null, this.Outbox, this.settings, UsageServer.Machine, this.server.Waits.WaitAsync, () => this.server.Now);

        usage.BoardOnScreen(UsageReporterTests.Board, CancellationToken.None);
        usage.Start();
        await usage.CheckInAsync();
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Task.Delay(50, TestContext.Current.CancellationToken);

        Assert.Equal(0, this.server.Waits.Pending(UsageContract.MinimumTimeOnScreen));
        Assert.Equal(0, this.server.Waits.Pending(UsageReporter.RetryInterval));
        Assert.False(usage.HasWaiting);
        Assert.False(File.Exists(this.Outbox));
        Assert.Empty(this.server.Posts);
    }

    // BoardViewOutbox: a view the server would no longer count is let go, a long backlog goes as
    // reports of at most 200, and past 5000 waiting the oldest go.
    [Fact]
    public void The_outbox_lets_old_views_go_and_sends_a_backlog_in_reports_of_200()
    {
        DateTimeOffset now = this.server.Now;
        var outbox = new BoardViewOutbox();
        outbox.Add(new BoardView { BoardId = "old", ViewedUtc = now - TimeSpan.FromDays(31) });

        for (int i = 0; i < 250; i++)
            outbox.Add(new BoardView { BoardId = $"board {i}", ViewedUtc = now });

        BoardViewReport first = outbox.NextReport(now, UsageServer.Machine)!;
        Assert.Equal(200, first.Views!.Count);
        Assert.Equal("board 0", first.Views[0].BoardId);
        Assert.Same(first, outbox.NextReport(now, UsageServer.Machine));

        outbox.Finished(first.BatchId);
        BoardViewReport second = outbox.NextReport(now, UsageServer.Machine)!;
        Assert.Equal(50, second.Views!.Count);
        Assert.NotEqual(first.BatchId, second.BatchId);

        outbox.Finished(second.BatchId);
        Assert.Null(outbox.NextReport(now, UsageServer.Machine));

        for (int i = 0; i < UsageContract.MaxWaitingViews + 3; i++)
            outbox.Add(new BoardView { BoardId = $"board {i}", ViewedUtc = now });

        Assert.Equal(UsageContract.MaxWaitingViews, outbox.Waiting.Count);
        Assert.Equal("board 3", outbox.Waiting[0].BoardId);
    }

    // As the desktop's BoardViewRules: exactly 30 days old, or a day ahead of the clock, still
    // counts - a moment more does not.
    [Fact]
    public void A_view_counts_until_30_days_old_and_from_up_to_a_day_ahead()
    {
        DateTimeOffset now = this.server.Now;

        Assert.True(UsageContract.IsCountable(now - UsageContract.MaxAge, now));
        Assert.False(UsageContract.IsCountable(now - UsageContract.MaxAge - TimeSpan.FromTicks(1), now));
        Assert.True(UsageContract.IsCountable(now + UsageContract.MaxAhead, now));
        Assert.False(UsageContract.IsCountable(now + UsageContract.MaxAhead + TimeSpan.FromTicks(1), now));
    }

    // A report still being sent goes again, whole and unchanged, while any of its views counts.
    [Fact]
    public void A_report_part_of_which_has_grown_too_old_is_still_sent_again_whole()
    {
        DateTimeOffset now = this.server.Now;
        var outbox = new BoardViewOutbox();
        outbox.Add(new BoardView { BoardId = "older", ViewedUtc = now - TimeSpan.FromDays(29) });
        outbox.Add(new BoardView { BoardId = "newer", ViewedUtc = now });
        BoardViewReport report = outbox.NextReport(now, UsageServer.Machine)!;

        Assert.Same(report, outbox.NextReport(now + TimeSpan.FromDays(2), UsageServer.Machine));
        Assert.Equal(["older", "newer"], report.Views!.Select(view => view.BoardId));
    }

    // Read back from its file, a report being sent goes again only as it went: one with no batch
    // id, or with a view that is not one, is let go.
    [Fact]
    public void A_report_being_sent_is_read_back_from_its_file_only_whole()
    {
        DateTimeOffset now = this.server.Now;

        BoardViewReport? ReadBack(string batchId, params string?[] boards) => BoardViewOutbox.FromJson(new BoardViewOutbox
        {
            Sending = new BoardViewReport { BatchId = batchId, Views = boards.Select(board => new BoardView { BoardId = board, ViewedUtc = now }).ToList() },
        }.ToJson()).Sending;

        Assert.Equal(["a", "b"], ReadBack("abc", "a", "b")!.Views!.Select(view => view.BoardId));
        Assert.Null(ReadBack("", "a", "b"));
        Assert.Null(ReadBack("abc", "a", " "));
    }

    [Theory]
    [InlineData("")]
    [InlineData("not json")]
    [InlineData("{\"waiting\":null,\"sending\":{\"batchId\":\"\",\"views\":null}}")]
    [InlineData("{\"waiting\":[{\"boardId\":null},{}]}")]
    [InlineData("{\"sending\":{\"views\":[{\"boardId\":\"Commodore/C64/250407\",\"viewedUtc\":\"2026-12-11T12:00:00+00:00\"}]}}")]
    public void An_outbox_file_that_will_not_read_is_an_empty_outbox(string content)
    {
        Assert.False(BoardViewOutbox.FromJson(content).HasAnything);
    }

    // A view of the board counted and in the file. The minute's send that follows is not the
    // test's: it is never let go.
    private async Task CountAsync(UsageReporter usage, string board)
    {
        int before = this.ViewsInFile();
        usage.BoardOnScreen(board, CancellationToken.None);
        this.server.Waits.Pass(UsageContract.MinimumTimeOnScreen);
        await Waits.Until(() => this.ViewsInFile() == before + 1);
    }

    private int ViewsInFile()
    {
        if (!File.Exists(this.Outbox))
            return 0;

        BoardViewOutbox outbox = BoardViewOutbox.FromJson(File.ReadAllText(this.Outbox));
        return outbox.Waiting.Count + (outbox.Sending?.Views?.Count ?? 0);
    }

    // The day number a check-in's form carries.
    private static string DayNumber(string body)
    {
        const string field = "&dayNumber=";
        int at = body.IndexOf(field, StringComparison.Ordinal);
        Assert.True(at >= 0, $"No day number in [{body}]");
        return body[(at + field.Length)..];
    }

    private static List<string?> Views(string body)
    {
        using JsonDocument report = JsonDocument.Parse(body);
        return report.RootElement.GetProperty("views").EnumerateArray().Select(view => view.GetProperty("boardId").GetString()).ToList();
    }
}
