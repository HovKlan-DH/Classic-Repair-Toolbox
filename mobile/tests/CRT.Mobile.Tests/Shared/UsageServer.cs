using System.Net;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Shared;

// A stand-in for the usage statistics' server: writes down each request posted to it and answers
// as told - 200 unless a test says otherwise. Its reporters wait on Waits, which a test lets go
// of when it wants the ten seconds, the minute or the quarter of an hour to have passed.
internal sealed class UsageServer : HttpMessageHandler
{
    public static readonly Uri Root = new("https://usage.example/api/");

    public static readonly UsageMachine Machine = new("CRT iPhone 1.0.0-test", "iOS", "iOS 26.2", "ARM 64-bit");

    private readonly Lock gate = new();
    private readonly List<(Uri Address, string? UserAgent, string? ContentType, string Body)> posts = [];

    public HttpStatusCode Status { get; set; } = HttpStatusCode.OK;

    public bool Offline { get; set; }

    // Holds each request, once written down, until a test lets it go - a send under way.
    public TaskCompletionSource? Gate { get; set; }

    public Waits Waits { get; } = new();

    public DateTimeOffset Now { get; set; } = new(2026, 12, 11, 12, 0, 0, TimeSpan.Zero);

    public List<(Uri Address, string? UserAgent, string? ContentType, string Body)> Posts
    {
        get
        {
            lock (this.gate)
                return [.. this.posts];
        }
    }

    // Counts and sends nothing - no server.
    public static UsageReporter Off(PhoneSettings settings) =>
        new(new HttpClient(), server: null, outboxFile: null, settings, UsageServer.Machine);

    public UsageReporter Reporter(PhoneSettings settings, string? outboxFile = null) =>
        new(new HttpClient(this), UsageServer.Root, outboxFile, settings, UsageServer.Machine, this.Waits.WaitAsync, () => this.Now);

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (this.Offline)
            throw new HttpRequestException("No network.");

        string body = request.Content is null ? string.Empty : await request.Content.ReadAsStringAsync(cancellationToken);
        string? userAgent = request.Headers.TryGetValues("User-Agent", out IEnumerable<string>? agents) ? string.Join(" ", agents) : null;

        lock (this.gate)
            this.posts.Add((request.RequestUri!, userAgent, request.Content?.Headers.ContentType?.MediaType, body));

        if (this.Gate is { } held)
            await held.Task;

        return new HttpResponseMessage(this.Status);
    }
}

// The reporter's waits, held until a test lets go of them - or cancelled, as Task.Delay is, when
// their token is.
internal sealed class Waits
{
    private readonly Lock gate = new();
    private readonly List<(TimeSpan Length, TaskCompletionSource Done)> pending = [];

    public Task WaitAsync(TimeSpan length, CancellationToken cancel)
    {
        var done = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

        lock (this.gate)
            this.pending.Add((length, done));

        cancel.Register(() => done.TrySetCanceled(cancel));
        return done.Task;
    }

    // How many waits of this length are under way.
    public int Pending(TimeSpan length)
    {
        lock (this.gate)
            return this.pending.Count(wait => wait.Length == length && !wait.Done.Task.IsCompleted);
    }

    // Every wait of this length under way is over.
    public void Pass(TimeSpan length)
    {
        List<TaskCompletionSource> over;

        lock (this.gate)
        {
            over = this.pending.Where(wait => wait.Length == length).Select(wait => wait.Done).ToList();
            this.pending.RemoveAll(wait => wait.Length == length);
        }

        foreach (TaskCompletionSource done in over)
            done.TrySetResult();
    }

    // Until the condition holds - the reporter goes on on its own after a wait.
    public static async Task Until(Func<bool> done)
    {
        for (int tries = 0; !done(); tries++)
        {
            if (tries > 500)
                throw new TimeoutException("It never happened.");

            await Task.Delay(10, TestContext.Current.CancellationToken);
        }
    }
}
