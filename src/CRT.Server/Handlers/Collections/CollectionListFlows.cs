using CRT.Server.Handlers.Accounts;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // THE WEBSITE'S LIST OF COLLECTIONS - THE ADMINISTRATOR'S ALONE (owner decisions, 2026-11-25: nobody but the administrator
    // sees a list of all collections; 2026-11-28, as the accounts for everybody went: "I (as web admin) still want to be able to
    // see all collections, so I can control it looks correct, but do remove comment possibilities etc."). Every collection not
    // deleted, newest first, one whose time is up left out - it is gone from that moment, as its page says. Nobody else signs in
    // on the website, so nobody else gets a list. Pure, as CollectionFlows is: the store handed in.
    //
    // *** IN PAGES OF PerPage, EVERY ONE REACHABLE (code review, 2026-11-28). *** With no account the list is the administrator's
    // one way to find a collection to take down, and up to 500 may come in a day: the newest 500 alone hid every older one. The
    // ones whose time is up are left out BY THE STORE, before a page is cut - left out after, a page showed fewer than it held.
    //
    // *** OVER IT, EVERY COLLECTION COUNTED AND THE COLLECTIONS SHARED PER DAY (owner request, 2026-11-29: "some kind of total
    // counters, so I can see how many collections in total - active ones and deleted ones. Maybe also some graphs showing created
    // collections per day"). *** The counts are of every collection ever shared, whichever page is shown; the days are the last
    // 30, 90 or 365 UTC days up to today (DailyBarChart.Ranges, the "Maintainer" tab's graph's), every day of them, deleted
    // collections counted on the day they were first shared.
    // ###########################################################################################
    public static class CollectionListFlows
    {
        public const int PerPage = 200;

        // As far back as the pages go: no cap but the one that keeps the offset a number (code review, 2026-11-28: a cap of 100
        // pages hid everything past the newest 20,000, and 500 a day kept a year is more than that).
        public const int LastPage = (int.MaxValue / CollectionListFlows.PerPage) - 1;

        // Null for anybody but the administrator. `page` from 1; one below 1 is the first, one past the last empty. `days`: the
        // chart's range - one DailyBarChart does not offer is its first.
        public static async Task<CollectionListPage?> ListForAsync(
            AccountRecord reader,
            ICollectionStore store,
            DateTimeOffset now,
            CancellationToken cancellationToken,
            int page = 1,
            int days = 30)
        {
            ArgumentNullException.ThrowIfNull(reader);

            if (!reader.IsAdministrator)
                return null;

            int shown = Math.Clamp(page, 1, CollectionListFlows.LastPage);
            int range = DailyBarChart.Ranges.Contains(days) ? days : DailyBarChart.Ranges[0];
            DateOnly today = DateOnly.FromDateTime(now.UtcDateTime);

            IReadOnlyList<CollectionRecord> rows =
                await store.ListAllLiveAsync(now, (shown - 1) * CollectionListFlows.PerPage, CollectionListFlows.PerPage + 1, cancellationToken);

            CollectionTotals totals = await store.CountTotalsAsync(now, cancellationToken);

            IReadOnlyList<CollectionsOnDay> counted =
                await store.CountCreatedPerDayAsync(today.AddDays(-(range - 1)), cancellationToken);

            return new CollectionListPage(
                rows.Take(CollectionListFlows.PerPage).ToList(),
                shown,
                HasOlder: rows.Count > CollectionListFlows.PerPage && shown < CollectionListFlows.LastPage,
                totals,
                CollectionListFlows.PerDay(counted, today, range));
        }

        // Every day of the range up to `today`, oldest first, with the collections first shared on it - 0 for a day the store
        // did not list.
        public static IReadOnlyList<CollectionsOnDay> PerDay(IEnumerable<CollectionsOnDay>? counted, DateOnly today, int days)
        {
            var shared = new Dictionary<DateOnly, int>();

            foreach (CollectionsOnDay day in counted ?? [])
                shared[day.Day] = shared.GetValueOrDefault(day.Day) + Math.Max(0, day.Count);

            return DailyBarChart.DaysUpTo(today, days).Select(day => new CollectionsOnDay(day, shared.GetValueOrDefault(day))).ToList();
        }

        // The page asked for, from the address's "page" ("?page=2") - the first for none, or none that is a number.
        public static int PageOf(string? asked) =>
            int.TryParse(asked, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int page) ? page : 1;

        // The chart's range asked for, from the address's "days" ("?days=90") - the first range for none, or one not offered.
        public static int DaysOf(string? asked) =>
            int.TryParse(asked, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int days) &&
            DailyBarChart.Ranges.Contains(days)
                ? days
                : DailyBarChart.Ranges[0];
    }

    // One page of the list: its collections, which page it is, and whether older ones follow - and every collection counted, and
    // the collections first shared on each day of the chart's range, oldest first.
    public sealed record CollectionListPage(
        IReadOnlyList<CollectionRecord> Collections,
        int Page,
        bool HasOlder,
        CollectionTotals? Totals = null,
        IReadOnlyList<CollectionsOnDay>? PerDay = null)
    {
        public int Days => this.PerDay?.Count ?? DailyBarChart.Ranges[0];
    }
}
