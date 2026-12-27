using System.Text.Json;
using System.Text.Json.Serialization;

namespace CRT.Mobile.Data;

// ###########################################################################################
// THE BOARD VIEWS WAITING TO BE SENT, AND THE ONE REPORT BEING SENT - the desktop CRT's
// BoardViewOutbox, kept in a small file so no view is lost to a closed app or a missing network.
//
//   Waiting - views counted and not yet in a report, oldest first.
//   Sending - the report sent and not yet answered. It is sent AGAIN, UNCHANGED - the same
//             BatchId and the same views - until an answer finishes it (UsageContract.IsDone),
//             so a report whose answer was lost is recognised by the server and never counted
//             twice. Views counted meanwhile wait behind it.
//
// A view older than UsageContract.MaxAge is let go - the server would not count it - and past
// MaxWaitingViews the oldest go, so a phone offline for months cannot grow the file for ever.
//
// Pure: UsageReporter reads and writes the file and talks to the server.
// ###########################################################################################
public sealed class BoardViewOutbox
{
    public List<BoardView> Waiting { get; set; } = [];

    public BoardViewReport? Sending { get; set; }

    [JsonIgnore]
    public bool HasAnything => this.Sending is not null || this.Waiting.Count > 0;

    public void Add(BoardView view)
    {
        this.Waiting.Add(view);

        if (this.Waiting.Count > UsageContract.MaxWaitingViews)
            this.Waiting.RemoveRange(0, this.Waiting.Count - UsageContract.MaxWaitingViews);
    }

    // The report to send now, or null when there is nothing worth sending: the one still being
    // sent if any of it still counts, otherwise a new one of the oldest waiting views (at most
    // MaxViewsPerReport), which then becomes the one being sent.
    public BoardViewReport? NextReport(DateTimeOffset now, UsageMachine machine)
    {
        if (this.Sending is { } sending)
        {
            if (sending.Views?.Any(view => UsageContract.IsCountable(view.ViewedUtc, now)) == true)
                return sending;

            // Too old to count, all of it: sent again it would only be refused.
            this.Sending = null;
        }

        this.Waiting.RemoveAll(view => !UsageContract.IsCountable(view.ViewedUtc, now));

        if (this.Waiting.Count == 0)
            return null;

        int take = Math.Min(UsageContract.MaxViewsPerReport, this.Waiting.Count);
        List<BoardView> views = this.Waiting.GetRange(0, take);
        this.Waiting.RemoveRange(0, take);

        this.Sending = new BoardViewReport
        {
            BatchId = Guid.NewGuid().ToString("N"),
            Version = machine.Version,
            OsHighlevel = machine.OsHighlevel,
            OsVersion = machine.OsVersion,
            Cpu = machine.Cpu,
            Views = views,
        };

        return this.Sending;
    }

    // The report with this batch id got its answer - it is done with.
    public void Finished(string batchId)
    {
        if (string.Equals(this.Sending?.BatchId, batchId, StringComparison.Ordinal))
            this.Sending = null;
    }

    public string ToJson() => JsonSerializer.Serialize(this, UsageJson.Default.BoardViewOutbox);

    // A file that will not read is an empty outbox - it costs the views in it, never the app.
    public static BoardViewOutbox FromJson(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
            return new BoardViewOutbox();

        try
        {
            BoardViewOutbox? read = JsonSerializer.Deserialize(json, UsageJson.Default.BoardViewOutbox);

            if (read is null)
                return new BoardViewOutbox();

            read.Waiting = read.Waiting?.Where(BoardViewOutbox.IsUsable).ToList() ?? [];

            if (read.Sending is { } sending &&
                (string.IsNullOrEmpty(sending.BatchId) || sending.Views is null || !sending.Views.All(BoardViewOutbox.IsUsable)))
                read.Sending = null;

            return read;
        }
        catch (JsonException)
        {
            return new BoardViewOutbox();
        }
    }

    private static bool IsUsable(BoardView? view) => !string.IsNullOrWhiteSpace(view?.BoardId);
}
