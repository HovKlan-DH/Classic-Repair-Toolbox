using System.Text;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // AT MOST SO MANY LARGE COLLECTION PAGES ARE PUT TOGETHER AT ONCE, AND EVERY VIEW OF ONE SHARES ITS BUILD (code-review loop,
    // 2026-11-29, Security). A page writes each component's info with every capture of it, up to
    // CollectionRules.MaximumComponentInfoLength - some 20 MB of HTML, and a few hundred MB of strings while it is put together -
    // and anybody may view any page, as often as the pages' limit allows: twenty views at once of one such collection ran the
    // box out of memory. So:
    //
    //   - a page whose component info is at most SmallPage - nearly every page - is put together at once, never waiting;
    //   - a larger one waits for one of BuiltAtOnce turns, and leaves as its UTF-8 bytes, its strings let go of;
    //   - the page everybody but the administrator sees (`sharedAs`, which names the collection as it now is) is kept SharedFor,
    //     at most SharedAtMostBytes of such pages - so many views at once of one large page wait for ONE build, and share one
    //     array however slowly each is read (a view of it waited behind every other large page's views until then).
    // ###########################################################################################
    public sealed class CollectionPageBuilds
    {
        public const int BuiltAtOnce = 2;

        public const long SmallPage = 1_000_000;

        public static readonly TimeSpan SharedFor = TimeSpan.FromMinutes(1);

        public const long SharedAtMostBytes = 64L * 1024 * 1024;

        // The service's - one for every page view.
        public static readonly CollectionPageBuilds Shared = new(CollectionPageBuilds.BuiltAtOnce);

        private readonly SemaphoreSlim thisTurns;

        private readonly TimeProvider thisTime;

        private readonly long thisSharedAtMostBytes;

        private readonly Lock thisKeptLock = new();

        private readonly Dictionary<string, (byte[] Page, DateTimeOffset Until)> thisKept = new(StringComparer.Ordinal);

        private long thisKeptBytes;

        public CollectionPageBuilds(int atOnce, TimeProvider? time = null, long sharedAtMostBytes = CollectionPageBuilds.SharedAtMostBytes)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(atOnce, 1);

            this.thisTurns = new SemaphoreSlim(atOnce, atOnce);
            this.thisTime = time ?? TimeProvider.System;
            this.thisSharedAtMostBytes = sharedAtMostBytes;
        }

        // ###########################################################################################
        // The name of the page every reader but the administrator sees - its collection as it now is: whatever changes what the page
        // shows (a share, a capture taken out) moves UpdatedUtc. Null for a page that is a reader's own - decided from the view as
        // it is to be shown (code review, 2026-11-29: decided from whether the route handed the view a change, it was never shared,
        // as the page's route always hands one): a signed-in reader, a delete asked, a refusal, a page offline, an answer not 200.
        // ###########################################################################################
        public static string? SharedKeyOf(CollectionRecord collection, CollectionPageView view, int status)
        {
            ArgumentNullException.ThrowIfNull(collection);
            ArgumentNullException.ThrowIfNull(view);

            return view is { Viewer: null, Csrf: null, RemovingCollection: false, Offline: CollectionOffline.No, PageErrors.Count: 0 } &&
                   status == StatusCodes.Status200OK
                ? $"{collection.Id}|{collection.UpdatedUtc.UtcTicks}|{collection.DeleteAtUtc.UtcTicks}|{collection.Images.Count}"
                : null;
        }

        // `size`: the page's component info as CollectionRules.ComponentInfoLengthOf bounds it. `sharedAs`: the page every such
        // reader sees (SharedKeyOf) - null for a reader's own.
        public async Task<byte[]> BuildAsync(Func<string> page, long size, string? sharedAs, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(page);

            if (size <= CollectionPageBuilds.SmallPage)
                return Encoding.UTF8.GetBytes(page());

            if (sharedAs is not null && this.KeptAs(sharedAs) is { } kept)
                return kept;

            await this.thisTurns.WaitAsync(cancellationToken);

            try
            {
                // Another view of it may have put it together while this one waited.
                if (sharedAs is not null && this.KeptAs(sharedAs) is { } builtMeanwhile)
                    return builtMeanwhile;

                byte[] built = Encoding.UTF8.GetBytes(page());

                if (sharedAs is not null)
                    this.Keep(sharedAs, built);

                return built;
            }
            finally
            {
                this.thisTurns.Release();
            }
        }

        private byte[]? KeptAs(string key)
        {
            lock (this.thisKeptLock)
            {
                return this.thisKept.TryGetValue(key, out (byte[] Page, DateTimeOffset Until) kept) && kept.Until > this.thisTime.GetUtcNow()
                    ? kept.Page
                    : null;
            }
        }

        // Kept while there is room: what is past its time goes first, then the oldest; a page larger than all the room is not kept.
        private void Keep(string key, byte[] page)
        {
            if (page.LongLength > this.thisSharedAtMostBytes)
                return;

            lock (this.thisKeptLock)
            {
                DateTimeOffset now = this.thisTime.GetUtcNow();

                this.Forget(key);

                foreach (string gone in this.thisKept.Where(pair => pair.Value.Until <= now).Select(pair => pair.Key).ToList())
                    this.Forget(gone);

                while (this.thisKeptBytes + page.LongLength > this.thisSharedAtMostBytes && this.thisKept.Count > 0)
                    this.Forget(this.thisKept.MinBy(pair => pair.Value.Until).Key);

                this.thisKept[key] = (page, now + CollectionPageBuilds.SharedFor);
                this.thisKeptBytes += page.LongLength;
            }
        }

        private void Forget(string key)
        {
            if (this.thisKept.Remove(key, out (byte[] Page, DateTimeOffset Until) gone))
                this.thisKeptBytes -= gone.Page.LongLength;
        }
    }
}
