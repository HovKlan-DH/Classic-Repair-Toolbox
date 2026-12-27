using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Email;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // "REPORT CONTENT" ON A SHARED COLLECTION'S PAGE (owner request, 2026-11-30: "If there is something on this page that should
    // not be here, then report it by a click [Report content] - and then it should send an email to me with the link and some
    // text explaining whey I receive the mail"; server 20.0.0). Anybody reading a collection's page reports it with one click -
    // a form posting to POST /collections/<id>/report, no script - and each administrator is mailed its link, what it is and
    // why the mail came (EmailTemplates.CollectionReported). Nothing about the reader is sent or kept but their internet
    // connection, in memory, for the day's count below.
    //
    // A click costs a reader nothing and mails the administrators, so the gate holds it back:
    //   - one internet connection (an IPv4 address, an IPv6 /56 - CollectionFlows.ConnectionOf) reports at most
    //     MaximumPerConnectionPerDay times a day;
    //   - a page is mailed about at most once a day - reported again within it, the reader is thanked and told the
    //     administrator knows already, and nothing more is mailed;
    //   - everybody together makes at most MaximumMailsPerDay report mails a day.
    // Kept in memory - the service is one process (the test instance another) - so a restart forgets the counts: at worst one
    // more day's worth. A form from another website is refused before any of it (AccountPages.IsFromAnotherSite).
    // ###########################################################################################
    public sealed class CollectionReportGate
    {
        public const int MaximumPerConnectionPerDay = 10;

        public const int MaximumMailsPerDay = 50;

        public static readonly TimeSpan Day = TimeSpan.FromDays(1);

        private readonly Lock thisLock = new();

        private readonly Dictionary<string, List<DateTimeOffset>> thisReportsByConnection = new(StringComparer.Ordinal);

        private readonly Dictionary<string, DateTimeOffset> thisMailedByCollection = new(StringComparer.Ordinal);

        private readonly List<DateTimeOffset> thisMails = [];

        // ###########################################################################################
        // A report of `collectionId` from `connection` at `now`: mail it (and it is counted as mailed - LetGo takes that back
        // when no mail could be sent), the administrator was told of it today already, or no more today.
        // ###########################################################################################
        public CollectionReportDecision Decide(string collectionId, string? connection, DateTimeOffset now)
        {
            ArgumentNullException.ThrowIfNull(collectionId);

            lock (this.thisLock)
            {
                this.ForgetBefore(now - CollectionReportGate.Day);

                string from = connection ?? CollectionFlows.UnknownConnection;

                if (!this.thisReportsByConnection.TryGetValue(from, out List<DateTimeOffset>? reports))
                    this.thisReportsByConnection[from] = reports = [];

                if (reports.Count >= CollectionReportGate.MaximumPerConnectionPerDay)
                    return CollectionReportDecision.NoMoreToday;

                if (this.thisMailedByCollection.ContainsKey(collectionId))
                {
                    reports.Add(now);
                    return CollectionReportDecision.ToldAlready;
                }

                if (this.thisMails.Count >= CollectionReportGate.MaximumMailsPerDay)
                    return CollectionReportDecision.NoMoreToday;

                reports.Add(now);
                this.thisMailedByCollection[collectionId] = now;
                this.thisMails.Add(now);

                return CollectionReportDecision.Mail;
            }
        }

        // No mail went for the report Decide said to mail at `now`: the page may be reported again, and the day's mails count
        // one fewer. The reader's own report stays counted.
        public void LetGo(string collectionId, DateTimeOffset now)
        {
            lock (this.thisLock)
            {
                if (this.thisMailedByCollection.TryGetValue(collectionId, out DateTimeOffset mailed) && mailed == now)
                    this.thisMailedByCollection.Remove(collectionId);

                this.thisMails.Remove(now);
            }
        }

        private void ForgetBefore(DateTimeOffset before)
        {
            foreach (string connection in this.thisReportsByConnection.Keys.ToList())
            {
                List<DateTimeOffset> reports = this.thisReportsByConnection[connection];
                reports.RemoveAll(when => when <= before);

                if (reports.Count == 0)
                    this.thisReportsByConnection.Remove(connection);
            }

            foreach (string collection in this.thisMailedByCollection.Where(pair => pair.Value <= before).Select(pair => pair.Key).ToList())
                this.thisMailedByCollection.Remove(collection);

            this.thisMails.RemoveAll(when => when <= before);
        }
    }

    public enum CollectionReportDecision
    {
        Mail,
        ToldAlready,
        NoMoreToday
    }

    public enum CollectionReportVerdict
    {
        // Each administrator mailed.
        Reported,

        // Reported today already - the administrator knows.
        ToldAlready,

        // No collection shown to everybody by that id - none, deleted, its time up or its sharing stopped.
        NotFound,

        // The day's reports are used up, this connection's or everybody's.
        NoMoreToday,

        // No mail could be handed to the mail system - nothing reported, try again.
        NotSent
    }

    // `Collection`: the one reported, for the page that thanks the reader - null when NotFound.
    public sealed record CollectionReportOutcome(CollectionReportVerdict Verdict, CollectionRecord? Collection);

    public static class CollectionReports
    {
        // ###########################################################################################
        // POST /collections/<id>/report. Only a collection everybody sees may be reported - none, deleted, gone or offline is
        // NotFound, and nothing is counted. Each administrator gets the mail; one that cannot be handed over is logged, and only
        // when none could be is the report given back (NotSent).
        // ###########################################################################################
        public static async Task<CollectionReportOutcome> ReportAsync(
            string? id,
            string? connection,
            CollectionReportGate gate,
            ICollectionStore store,
            IAccountStore accounts,
            IEmailSender mailer,
            string siteBaseUrl,
            DateTimeOffset now,
            ILogger? logger,
            CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(gate);
            ArgumentNullException.ThrowIfNull(accounts);
            ArgumentNullException.ThrowIfNull(mailer);

            ShownCollection? shown = await CollectionFlows.FindShownToAsync(id, viewer: null, store, now, cancellationToken);

            if (shown is null || shown.IsWithheld || shown.IsOffline)
                return new CollectionReportOutcome(CollectionReportVerdict.NotFound, null);

            CollectionRecord collection = shown.Collection;

            switch (gate.Decide(collection.Id, connection, now))
            {
                case CollectionReportDecision.NoMoreToday:
                    return new CollectionReportOutcome(CollectionReportVerdict.NoMoreToday, collection);

                case CollectionReportDecision.ToldAlready:
                    return new CollectionReportOutcome(CollectionReportVerdict.ToldAlready, collection);
            }

            string pageUrl = CollectionRules.PageUrl(siteBaseUrl, collection.Id);
            string signInUrl = CollectionPages.SignInBackTo(siteBaseUrl, CollectionPages.PagePath(siteBaseUrl, collection.Id));
            bool handedOver = false;

            try
            {
                // The mail system keeps what it cannot send now and tries again (OutboxEmailSender) - so a mail handed over
                // is a report made.
                foreach (AccountRecord administrator in await accounts.GetAdministratorsAsync(CancellationToken.None))
                {
                    try
                    {
                        await mailer.SendAsync(
                            EmailTemplates.CollectionReported(
                                administrator.Email,
                                pageUrl,
                                signInUrl,
                                CollectionPages.NameOf(collection),
                                CollectionPages.BoardLine(collection),
                                collection.Images.Count,
                                administrator.DisplayName),
                            CancellationToken.None);

                        handedOver = true;
                    }
                    catch (Exception ex)
                    {
                        logger?.LogWarning(ex, "The report of collection {Id} could not be mailed to an administrator.", collection.Id);
                    }
                }
            }
            catch (Exception ex)
            {
                logger?.LogWarning(ex, "The administrators could not be found to mail the report of collection {Id}.", collection.Id);
            }

            if (!handedOver)
            {
                gate.LetGo(collection.Id, now);
                return new CollectionReportOutcome(CollectionReportVerdict.NotSent, collection);
            }

            return new CollectionReportOutcome(CollectionReportVerdict.Reported, collection);
        }
    }
}
