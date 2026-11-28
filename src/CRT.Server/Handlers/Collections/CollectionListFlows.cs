using CRT.Server.Handlers.Accounts;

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
    // ###########################################################################################
    public static class CollectionListFlows
    {
        public const int PerPage = 200;

        // As far back as the pages go: no cap but the one that keeps the offset a number (code review, 2026-11-28: a cap of 100
        // pages hid everything past the newest 20,000, and 500 a day kept a year is more than that).
        public const int LastPage = (int.MaxValue / CollectionListFlows.PerPage) - 1;

        // Null for anybody but the administrator. `page` from 1; one below 1 is the first, one past the last empty.
        public static async Task<CollectionListPage?> ListForAsync(
            AccountRecord reader,
            ICollectionStore store,
            DateTimeOffset now,
            CancellationToken cancellationToken,
            int page = 1)
        {
            ArgumentNullException.ThrowIfNull(reader);

            if (!reader.IsAdministrator)
                return null;

            int shown = Math.Clamp(page, 1, CollectionListFlows.LastPage);

            IReadOnlyList<CollectionRecord> rows =
                await store.ListAllLiveAsync(now, (shown - 1) * CollectionListFlows.PerPage, CollectionListFlows.PerPage + 1, cancellationToken);

            return new CollectionListPage(
                rows.Take(CollectionListFlows.PerPage).ToList(),
                shown,
                HasOlder: rows.Count > CollectionListFlows.PerPage && shown < CollectionListFlows.LastPage);
        }

        // The page asked for, from the address's "page" ("?page=2") - the first for none, or none that is a number.
        public static int PageOf(string? asked) =>
            int.TryParse(asked, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int page) ? page : 1;
    }

    // One page of the list: its collections, which page it is, and whether older ones follow.
    public sealed record CollectionListPage(IReadOnlyList<CollectionRecord> Collections, int Page, bool HasOlder);
}
