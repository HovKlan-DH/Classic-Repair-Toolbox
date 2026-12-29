using System.Text;

namespace CRT.Mobile.Data;

// ###########################################################################################
// USAGE STATISTICS FROM THE PHONE (owner request, 2026-12-11: "In the CRT application I do track
// which boards the users views ... Also the application sends a "ping home" at launch, so I can
// get the OS and version", then "OK, then do option 2" - with a switch in Settings, on at first):
// the desktop CRT's launch check-in (OnlineServices.CheckInVersionAsync) and board views
// (BoardViewReporter, Main.BoardViews), to the same server, as UsageContract describes them.
//
//   Start      - the app is on the screen, at its start and each time it comes back: the check-in
//                (at most one a day - CheckInAsync), then whatever views still wait, then both again
//                every RetryInterval while it stays there - a send that found no network is tried
//                again without waiting for the next board or the next start, and a day that changed
//                is checked in for.
//   Stop       - the app left the screen: nothing is counted or sent until it is back.
//   BoardOnScreen - a board page opened: once it has been open MinimumTimeOnScreen (pages
//                further in, on the same board, count as the board), the view is kept in the
//                outbox file, and sent SendDelay later - so several boards in a row go as one
//                report. A page closed sooner counts nothing, and one the app was left on starts
//                its ten seconds again as the app comes back.
//   Apply      - the Settings switch changed: turned off, the views still waiting are deleted
//                with their file (the day number already went with the switch - PhoneSettings),
//                and nothing more is counted or sent until it is on again; turned on, today's
//                check-in goes at once.
//
// Off without a server (`server` null) - the desktop preview, a Debug build, the tests that do
// not ask for one: then it counts nothing and sends nothing. Nothing it does ever fails the app:
// no network, a timeout or an error answer only leaves the views waiting.
// ###########################################################################################
public sealed class UsageReporter
{
    // The desktop CRT's AppConfig: a check-in's and a report's timeouts, the wait after a view
    // before sending, and how often waiting views are tried again.
    private static readonly TimeSpan CheckInTimeout = TimeSpan.FromSeconds(10);
    private static readonly TimeSpan ReportTimeout = TimeSpan.FromSeconds(20);
    public static readonly TimeSpan SendDelay = TimeSpan.FromMinutes(1);
    public static readonly TimeSpan RetryInterval = TimeSpan.FromMinutes(15);

    // The next try after a check-in that got no answer at all (RunAsync) - "not now" (429) and a
    // server fault wait the quarter hour.
    public static readonly TimeSpan CheckInRetry = TimeSpan.FromMinutes(2);

    // The most reports one send makes - a long backlog goes over a few sends.
    private const int MaxReportsPerSend = 10;

    private readonly HttpClient http;
    private readonly Uri? server;
    private readonly string? outboxFile;
    private readonly PhoneSettings settings;
    private readonly UsageMachine machine;
    private readonly Func<TimeSpan, CancellationToken, Task> wait;
    private readonly Func<DateTimeOffset> clock;
    private readonly Lock gate = new();
    private BoardViewOutbox? outbox;
    private int sending;
    private int sendScheduled;

    // Cancelled as the app leaves the screen, a new one as it comes back. The app is on it from the
    // start: no page opens before it is.
    private CancellationTokenSource leaving = new();

    // Start's own round is going (RunAsync).
    private bool running;

    // The board pages open and not counted yet.
    private readonly List<OpenBoard> uncounted = [];

    private readonly Lock checkInGate = new();
    private Task checkIn = Task.CompletedTask;
    private bool checkInMissed;

    public UsageReporter(
        HttpClient http,
        Uri? server,
        string? outboxFile,
        PhoneSettings settings,
        UsageMachine machine,
        Func<TimeSpan, CancellationToken, Task>? wait = null,
        Func<DateTimeOffset>? clock = null)
    {
        this.http = http;
        this.server = server;
        this.outboxFile = outboxFile;
        this.settings = settings;
        this.machine = machine;
        this.wait = wait ?? Task.Delay;
        this.clock = clock ?? (() => DateTimeOffset.UtcNow);
    }

    private bool Sends => this.server is not null && this.settings.SendUsage;

    // Views counted and not yet answered for.
    public bool HasWaiting
    {
        get
        {
            lock (this.gate)
                return this.Outbox.HasAnything;
        }
    }

    // Told again while it is on the screen, it does nothing.
    public void Start()
    {
        CancellationToken left;
        OpenBoard[] lookedAtAgain = [];

        lock (this.gate)
        {
            if (this.server is null || this.running)
                return;

            this.running = true;

            if (this.leaving.IsCancellationRequested)
            {
                this.leaving = new CancellationTokenSource();
                lookedAtAgain = [.. this.uncounted];
            }

            left = this.leaving.Token;
        }

        _ = this.RunAsync(left);

        foreach (OpenBoard board in lookedAtAgain)
            _ = this.CountAsync(board, left);
    }

    // ###########################################################################################
    // *** A PHONE COUNTED ON DAYS NOBODY OPENED THE APP (code review, 2026-12-29). *** iOS suspends an
    // app that is off the screen, and the quarter hours with it, but an Android phone may let it run
    // on: left open on Monday, it checked in on Tuesday by itself - and About says once on each day
    // the app is used. So did a board: opened, and the app left after three seconds, it counted as
    // looked at for ten.
    // ###########################################################################################
    public void Stop()
    {
        lock (this.gate)
        {
            this.running = false;
            this.leaving.Cancel();
        }
    }

    private async Task RunAsync(CancellationToken left)
    {
        await this.CheckInAsync();
        await this.SendWaitingAsync();

        while (true)
        {
            // Sooner after a check-in with no answer (code review, 2026-12-12): iOS often fails a
            // request made the moment the app comes back, and a short look at the app was gone
            // before the quarter hour.
            try
            {
                await this.wait(Volatile.Read(ref this.checkInMissed) ? UsageReporter.CheckInRetry : UsageReporter.RetryInterval, left);
            }
            catch (OperationCanceledException)
            {
                return;
            }

            if (left.IsCancellationRequested)
                return;

            // Nothing once today's was answered - see CheckInAsync.
            await this.CheckInAsync();

            if (this.HasWaiting)
                await this.SendWaitingAsync();
        }
    }

    // ###########################################################################################
    // *** AT MOST ONCE A DAY, WITH THE DAY'S NUMBER (the desktop CRT 4.1's OnlineServices.CheckIn,
    // owner decisions, 2026-12-12). *** The server stores no address, so a check-in a day is what
    // counts the phones in use that day: none on a day the server already answered one - the
    // server's day, Danish time (UsageContract.DayOf) - and one not answered (no network, a server
    // fault) is tried again with the same day number, which the server then counts once.
    //
    // *** NOT ONLY AT THE START, UNLIKE THE DESKTOP (owner request, 2026-12-12: "also check in when
    // the day changes"). *** iOS keeps an app suspended in the background for days, so a phone
    // opened every day may start the app once: checked in for only at the start, it counted on that
    // day alone. So it is asked here each time the app comes back to the screen, and every
    // RetryInterval while it stays there - which also tries again soon a check-in that found no
    // network.
    //
    // One at a time: asked for while one is on its way, it is that one. An Android phone's new screen
    // asks twice at once, by Start and by Apply (code review, 2026-12-29).
    // ###########################################################################################
    public Task CheckInAsync()
    {
        lock (this.checkInGate)
            return this.checkIn = this.checkIn.IsCompleted ? this.CheckInOnceAsync() : this.checkIn;
    }

    private async Task CheckInOnceAsync()
    {
        Volatile.Write(ref this.checkInMissed, false);

        if (!this.Sends)
            return;

        string today = UsageContract.DayOf(this.clock());

        if (string.Equals(this.settings.LastCheckInDay, today, StringComparison.Ordinal))
            return;

        using var request = new HttpRequestMessage(HttpMethod.Post, new Uri(this.server!, UsageContract.CheckInPath))
        {
            Content = UsageContract.CheckInForm(this.machine, this.settings.CheckInDayNumberFor(today)),
        };

        int status = await this.PostAsync(request, UsageReporter.CheckInTimeout);
        Volatile.Write(ref this.checkInMissed, status == 0);

        // Done for the day when answered - or refused (400, ...): sent again it would be refused
        // again, every RetryInterval all day (code review, 2026-12-12). The desktop marks only a 2xx,
        // but it sends only at the start.
        if (UsageContract.IsDone(status))
            this.settings.NoteCheckedIn(today);
    }

    // A board page opened; `closing` is cancelled when it closes.
    public void BoardOnScreen(string boardId, CancellationToken closing)
    {
        if (this.server is null || string.IsNullOrWhiteSpace(boardId))
            return;

        var board = new OpenBoard(boardId, closing);
        CancellationToken left;

        lock (this.gate)
        {
            this.uncounted.Add(board);
            left = this.leaving.Token;
        }

        _ = this.CountAsync(board, left);
    }

    // A page's own: two pages of one board are two.
    private sealed class OpenBoard(string id, CancellationToken closing)
    {
        public string Id => id;

        public CancellationToken Closing => closing;
    }

    private async Task CountAsync(OpenBoard board, CancellationToken left)
    {
        using (var gone = CancellationTokenSource.CreateLinkedTokenSource(board.Closing, left))
        {
            try
            {
                await this.wait(UsageContract.MinimumTimeOnScreen, gone.Token);
            }
            catch (OperationCanceledException)
            {
                // Closed, or the app was left - told apart below.
            }
        }

        lock (this.gate)
        {
            // Left with the page open: counted anew from Start.
            if (left.IsCancellationRequested && !board.Closing.IsCancellationRequested)
                return;

            this.uncounted.Remove(board);

            if (board.Closing.IsCancellationRequested || !this.Sends)
                return;

            this.Outbox.Add(new BoardView { BoardId = board.Id, ViewedUtc = this.clock(), FromBeta = false });
            this.Save();
        }

        this.ScheduleSend();
    }

    // Once SendDelay after the first view not yet sent - not restarted by the next, so a view
    // waits at most that. The app off the screen by then, it goes as the app comes back (RunAsync).
    private void ScheduleSend()
    {
        if (Interlocked.Exchange(ref this.sendScheduled, 1) == 1)
            return;

        _ = SendLaterAsync();

        async Task SendLaterAsync()
        {
            await this.wait(UsageReporter.SendDelay, CancellationToken.None);
            Volatile.Write(ref this.sendScheduled, 0);
            bool left;

            lock (this.gate)
                left = this.leaving.IsCancellationRequested;

            if (!left)
                await this.SendWaitingAsync();
        }
    }

    // Sends what waits, one report at a time, until nothing waits, the server says "not now", or
    // MaxReportsPerSend went. Each report is saved as the one being sent BEFORE it goes, so a
    // report whose answer is lost - or an app closed meanwhile - sends it again unchanged.
    // One send at a time: a second, while one runs, does nothing.
    public async Task SendWaitingAsync()
    {
        if (!this.Sends || Interlocked.Exchange(ref this.sending, 1) == 1)
            return;

        try
        {
            for (int sent = 0; sent < UsageReporter.MaxReportsPerSend && this.Sends; sent++)
            {
                BoardViewReport? report;

                lock (this.gate)
                {
                    report = this.Outbox.NextReport(this.clock(), this.machine);
                    this.Save();
                }

                if (report is null)
                    return;

                using var request = new HttpRequestMessage(HttpMethod.Post, new Uri(this.server!, UsageContract.BoardViewsPath))
                {
                    Content = new StringContent(UsageContract.ToJson(report), Encoding.UTF8, "application/json"),
                };

                if (!UsageContract.IsDone(await this.PostAsync(request, UsageReporter.ReportTimeout)))
                    return;

                lock (this.gate)
                {
                    this.Outbox.Finished(report.BatchId);
                    this.Save();
                }
            }
        }
        finally
        {
            Volatile.Write(ref this.sending, 0);
        }
    }

    // A setting changed. Usage statistics on: today's check-in, if it is still to go (code review,
    // 2026-12-12: turned back on, it waited for the quarter hour). Off: what waits is deleted, file
    // and all.
    public void Apply()
    {
        if (this.settings.SendUsage)
        {
            bool shown;

            lock (this.gate)
                shown = this.running;

            if (shown)
                _ = this.CheckInAsync();

            return;
        }

        lock (this.gate)
        {
            this.outbox = new BoardViewOutbox();

            try
            {
                if (this.outboxFile is not null)
                    File.Delete(this.outboxFile);
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException)
            {
                // Read again at the next start, and deleted then if still off.
            }
        }
    }

    // The server's status, or 0 for no answer at all.
    private async Task<int> PostAsync(HttpRequestMessage request, TimeSpan timeout)
    {
        request.Headers.TryAddWithoutValidation("User-Agent", this.machine.Version);

        using var cancel = new CancellationTokenSource(timeout);

        try
        {
            using HttpResponseMessage response = await this.http.SendAsync(request, cancel.Token);
            return (int)response.StatusCode;
        }
        catch (Exception e) when (e is HttpRequestException or OperationCanceledException or IOException)
        {
            return 0;
        }
    }

    // Read from its file the first time it is needed - and, with the switch off, never kept.
    private BoardViewOutbox Outbox
    {
        get
        {
            if (this.outbox is null)
            {
                string? json = null;

                try
                {
                    if (this.outboxFile is not null && File.Exists(this.outboxFile))
                        json = File.ReadAllText(this.outboxFile);
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    // Unreadable: an empty outbox, as a file that will not parse is.
                }

                this.outbox = BoardViewOutbox.FromJson(json);
            }

            return this.outbox;
        }
    }

    // Written whole to a file beside it, then moved over it: a phone switched off mid-write
    // keeps the last whole outbox. One that cannot be written keeps the views for this run only.
    // Never with the switch off: a send that was under way then would write its file again.
    private void Save()
    {
        if (this.outboxFile is null || !this.settings.SendUsage)
            return;

        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(this.outboxFile)!);
            string part = this.outboxFile + ".part";
            File.WriteAllText(part, this.Outbox.ToJson());
            File.Move(part, this.outboxFile, overwrite: true);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            // Kept in memory until the app closes.
        }
    }
}
