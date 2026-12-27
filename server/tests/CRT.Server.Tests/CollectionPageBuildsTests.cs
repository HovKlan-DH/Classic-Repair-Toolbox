using CRT.Server.Handlers.Collections;
using Microsoft.AspNetCore.Http;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Code-review loop, 2026-11-29, Security: a collection's page may be some 20 MB of HTML, a few hundred MB of strings while it
    // is put together, and anybody may view it - twenty views at once ran the box out of memory. So a large page waits for one of
    // a few turns, every view of the page everybody sees shares one build of it for a while, and a small page - nearly every
    // page - never waits behind large ones (CollectionPageBuilds).
    // ###########################################################################################
    public sealed class CollectionPageBuildsTests
    {
        private const long Large = CollectionPageBuilds.SmallPage + 1;

        [Fact]
        public async Task No_more_large_pages_than_its_turns_are_put_together_at_once()
        {
            var builds = new CollectionPageBuilds(2);
            using var hold = new ManualResetEventSlim(false);
            int running = 0, most = 0;

            string Page()
            {
                int now = Interlocked.Increment(ref running);
                InterlockedMax(ref most, now);
                hold.Wait(TimeSpan.FromSeconds(10));
                Interlocked.Decrement(ref running);
                return "<p>é</p>";
            }

            Task<byte[]>[] views = Enumerable.Range(0, 5).Select(_ => Task.Run(() => builds.BuildAsync(Page, Large, sharedAs: null, CancellationToken.None))).ToArray();

            // Two are put together; the others wait for a turn - and a small page does not.
            await Until(() => Volatile.Read(ref running) == 2);
            await Task.Delay(100);
            Assert.Equal(2, Volatile.Read(ref running));
            Assert.All(views, view => Assert.False(view.IsCompleted));

            Assert.Equal("small"u8.ToArray(), await builds.BuildAsync(() => "small", CollectionPageBuilds.SmallPage, sharedAs: null, CancellationToken.None));

            hold.Set();
            byte[][] pages = await Task.WhenAll(views);

            Assert.Equal(2, most);
            Assert.All(pages, page => Assert.Equal("<p>é</p>"u8.ToArray(), page));
        }

        // Many views at once of the page everybody sees wait for ONE build and share its bytes - put together again only once its
        // time is up, or as the collection changes (another key).
        [Fact]
        public async Task Views_of_the_page_everybody_sees_share_one_build_a_while()
        {
            var time = new MovingTime(new DateTimeOffset(2026, 11, 29, 12, 0, 0, TimeSpan.Zero));
            var builds = new CollectionPageBuilds(1, time);
            using var hold = new ManualResetEventSlim(false);
            int built = 0;

            string Page()
            {
                Interlocked.Increment(ref built);
                hold.Wait(TimeSpan.FromSeconds(10));
                return "page";
            }

            Task<byte[]>[] views = Enumerable.Range(0, 4).Select(_ => Task.Run(() => builds.BuildAsync(Page, Large, "abc|1", CancellationToken.None))).ToArray();

            await Until(() => Volatile.Read(ref built) == 1);
            hold.Set();
            byte[][] pages = await Task.WhenAll(views);

            Assert.Equal(1, built);
            Assert.All(pages, page => Assert.Same(pages[0], page));

            await builds.BuildAsync(Page, Large, "abc|2", CancellationToken.None);
            Assert.Equal(2, built);

            time.Now += CollectionPageBuilds.SharedFor;
            await builds.BuildAsync(Page, Large, "abc|1", CancellationToken.None);
            Assert.Equal(3, built);
        }

        // At most so many bytes of such pages are kept - the oldest let go of for a new one, one larger than all the room never kept.
        [Fact]
        public async Task At_most_so_many_bytes_of_shared_pages_are_kept()
        {
            var time = new MovingTime(new DateTimeOffset(2026, 11, 29, 12, 0, 0, TimeSpan.Zero));
            var builds = new CollectionPageBuilds(1, time, sharedAtMostBytes: 10);
            int built = 0;

            Func<string> Page(string text) => () =>
            {
                built++;
                return text;
            };

            await builds.BuildAsync(Page("aaaaa"), Large, "a", CancellationToken.None);
            time.Now += TimeSpan.FromSeconds(1);
            await builds.BuildAsync(Page("bbbbb"), Large, "b", CancellationToken.None);
            await builds.BuildAsync(Page("ccccc"), Large, "c", CancellationToken.None);

            // "a" made room for "c"; "b" and "c" are kept.
            await builds.BuildAsync(Page("bbbbb"), Large, "b", CancellationToken.None);
            await builds.BuildAsync(Page("ccccc"), Large, "c", CancellationToken.None);
            Assert.Equal(3, built);

            await builds.BuildAsync(Page("aaaaa"), Large, "a", CancellationToken.None);
            Assert.Equal(4, built);

            await builds.BuildAsync(Page(new string('x', 11)), Large, "x", CancellationToken.None);
            await builds.BuildAsync(Page(new string('x', 11)), Large, "x", CancellationToken.None);
            Assert.Equal(6, built);
        }

        // ###########################################################################################
        // Which views share one build: the page everybody but the administrator sees, decided from the view as it is to be shown
        // (code review, 2026-11-29: decided from whether the page's route handed it a change - which it always does - no view ever
        // shared one), named by the collection as it now is.
        // ###########################################################################################
        [Fact]
        public void The_page_everybody_sees_is_shared_and_a_reader_s_own_never()
        {
            CollectionRecord collection = new(
                "k7mq3x9vbn2p", null, "Commodore 64", "250407", "PAL", null, null, [],
                new DateTimeOffset(2026, 11, 29, 10, 0, 0, TimeSpan.Zero), new DateTimeOffset(2026, 11, 29, 11, 0, 0, TimeSpan.Zero),
                new DateTimeOffset(2027, 11, 30, 0, 0, 0, TimeSpan.Zero), null, null, [], 0);
            var anybody = new CollectionPageView { FileUrl = _ => null };

            string? key = CollectionPageBuilds.SharedKeyOf(collection, anybody with { RemovingCollection = false }, StatusCodes.Status200OK);

            Assert.NotNull(key);
            Assert.Equal(key, CollectionPageBuilds.SharedKeyOf(collection, anybody, StatusCodes.Status200OK));

            // Changed - shared again, a capture taken out - it is another page.
            Assert.NotEqual(key, CollectionPageBuilds.SharedKeyOf(collection with { UpdatedUtc = collection.UpdatedUtc.AddSeconds(1) }, anybody, StatusCodes.Status200OK));

            Assert.Null(CollectionPageBuilds.SharedKeyOf(collection, anybody with { Viewer = new CollectionViewer(1, "Dennis", IsAdministrator: true) }, StatusCodes.Status200OK));
            Assert.Null(CollectionPageBuilds.SharedKeyOf(collection, anybody with { RemovingCollection = true }, StatusCodes.Status200OK));
            Assert.Null(CollectionPageBuilds.SharedKeyOf(collection, anybody with { PageErrors = ["Refused."] }, StatusCodes.Status200OK));
            Assert.Null(CollectionPageBuilds.SharedKeyOf(collection, anybody with { Offline = CollectionOffline.SharingStopped }, StatusCodes.Status200OK));
            Assert.Null(CollectionPageBuilds.SharedKeyOf(collection, anybody, StatusCodes.Status400BadRequest));
        }

        // A view that gives up while it waits for its turn takes none.
        [Fact]
        public async Task A_view_that_gives_up_waiting_takes_no_turn()
        {
            var builds = new CollectionPageBuilds(1);
            using var entered = new ManualResetEventSlim(false);
            using var hold = new ManualResetEventSlim(false);
            using var giveUp = new CancellationTokenSource();

            Task<byte[]> first = Task.Run(() => builds.BuildAsync(
                () =>
                {
                    entered.Set();
                    hold.Wait(TimeSpan.FromSeconds(10));
                    return "a";
                },
                Large,
                sharedAs: null,
                CancellationToken.None));

            Assert.True(entered.Wait(TimeSpan.FromSeconds(10)));

            Task<byte[]> waiting = builds.BuildAsync(() => "b", Large, sharedAs: null, giveUp.Token);
            await giveUp.CancelAsync();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);

            hold.Set();
            Assert.Equal("a"u8.ToArray(), await first);
            Assert.Equal("c"u8.ToArray(), await builds.BuildAsync(() => "c", Large, sharedAs: null, CancellationToken.None));
        }

        private static void InterlockedMax(ref int target, int value)
        {
            int seen;

            do
            {
                seen = Volatile.Read(ref target);
            }
            while (value > seen && Interlocked.CompareExchange(ref target, value, seen) != seen);
        }

        private static async Task Until(Func<bool> condition)
        {
            for (int i = 0; i < 200 && !condition(); i++)
                await Task.Delay(25);

            Assert.True(condition(), "Gave up waiting.");
        }

        private sealed class MovingTime(DateTimeOffset now) : TimeProvider
        {
            public DateTimeOffset Now { get; set; } = now;

            public override DateTimeOffset GetUtcNow() => this.Now;
        }
    }
}
