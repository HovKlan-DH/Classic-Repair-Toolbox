using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Collections;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // The website's list of collections (CollectionListFlows): the administrator's alone - every collection, so the pages can be
    // checked (owner request, 2026-11-28: "I (as web admin) still want to be able to see all collections") - and nobody else's.
    // ###########################################################################################
    public sealed class CollectionListFlowsTests
    {
        private static readonly DateTimeOffset Now = new(2026, 11, 26, 12, 0, 0, TimeSpan.Zero);

        private static readonly string Sha = new('a', 64);

        private readonly FakeCollectionStore thisStore = new();

        private static readonly AccountRecord AMaintainer = Account(2, "bo@example.com", "Bo");

        private static readonly AccountRecord Administrator = Account(9, "admin@example.com", "Dennis@CRT", administrator: true);

        public CollectionListFlowsTests()
        {
            this.Collection("first2222222", Now.AddDays(-3));
            this.Collection("newest222222", Now.AddDays(-1));
            this.Collection("middle222222", Now.AddDays(-2));
        }

        private static AccountRecord Account(long id, string email, string name, bool administrator = false) =>
            new(id, email, email, "hash", name, true, administrator, IsLocked: false, Now.AddDays(-10), null);

        private void Collection(string id, DateTimeOffset created, string? ownerKeyHash = "0f") =>
            this.thisStore.Collections[id] = new CollectionRecord(
                id, ownerKeyHash, "Commodore 64", "250407", "PAL", id, null, [], created, created, created.AddYears(1), null, null,
                [new CollectionImageRecord(new CollectionImageEntry(Sha, "U7", "12", "/RAS", null, null, null, null, null, created), 800, 480)],
                1);

        private async Task<IReadOnlyList<CollectionRecord>?> ListAsync(AccountRecord reader) =>
            (await CollectionListFlows.ListForAsync(reader, this.thisStore, Now, CancellationToken.None))?.Collections;

        // *** IN PAGES, EVERY ONE REACHABLE (code review, 2026-11-28) *** - the newest 500 alone hid every older one, the list
        // being the administrator's one way to a collection to take down. The ones whose time is up are left out before a page is
        // cut, so a page is full while more follow; a page past the last is the last.
        [Fact]
        public async Task The_list_comes_in_pages_and_every_collection_is_on_one()
        {
            for (int i = 0; i < CollectionListFlows.PerPage + 5; i++)
                this.Collection($"p{i:D11}", Now.AddMinutes(-i - 10));

            // Gone at once - its time up - so the first page is still full of live ones.
            this.thisStore.Collections["p00000000000"] = this.thisStore.Collections["p00000000000"] with { DeleteAtUtc = Now };

            CollectionListPage first = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None))!;
            CollectionListPage second = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, page: 2))!;

            Assert.Equal(CollectionListFlows.PerPage, first.Collections.Count);
            Assert.True(first.HasOlder);
            Assert.DoesNotContain(first.Collections, collection => collection.Id == "p00000000000");

            // 204 live made here and the 3 of the constructor: 207 in all, 7 on the second page.
            Assert.Equal(2, second.Page);
            Assert.False(second.HasOlder);
            Assert.Equal(7, second.Collections.Count);
            Assert.Empty(first.Collections.Select(collection => collection.Id).Intersect(second.Collections.Select(collection => collection.Id)));
            Assert.Equal("first2222222", second.Collections[^1].Id);

            Assert.Equal(1, (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, page: 0))!.Page);

            // A page past the last is empty and says nothing follows; one past what an offset can say is the last there is.
            CollectionListPage far = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, page: 9999))!;
            Assert.Equal((9999, 0, false), (far.Page, far.Collections.Count, far.HasOlder));
            Assert.Equal(CollectionListFlows.LastPage, (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, page: int.MaxValue))!.Page);
        }

        [Theory]
        [InlineData(null, 1)]
        [InlineData("", 1)]
        [InlineData("2", 2)]
        [InlineData("-3", 1)]
        [InlineData("2x", 1)]
        public void The_page_asked_for_is_a_number_or_the_first(string? asked, int page) =>
            Assert.Equal(page, CollectionListFlows.PageOf(asked));

        // Newest first, each counted - a collection shared with an account before server 17.0.0 (owned by no key) too.
        [Fact]
        public async Task The_administrator_sees_every_collection_newest_first()
        {
            this.Collection("fromanaccnt2", Now.AddHours(-1), ownerKeyHash: null);

            IReadOnlyList<CollectionRecord>? all = await this.ListAsync(Administrator);

            Assert.Equal(["fromanaccnt2", "newest222222", "middle222222", "first2222222"], all!.Select(collection => collection.Id));
            Assert.All(all!, collection => Assert.Equal(1, collection.ImageCount));
        }

        // Nobody else signs in on the website - a maintainer's session there gets no list either.
        [Fact]
        public async Task Nobody_but_the_administrator_gets_a_list()
        {
            Assert.Null(await this.ListAsync(AMaintainer));
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "some kind of total counters, so I can see how many collections in total - active ones and
        // deleted ones" - every collection ever shared, whichever page is shown: one whose time is up counts as expired before the
        // hourly sweep marks it, as it is gone from that moment; the images are the active ones'; the views are every one's,
        // deleted ones too.
        // ###########################################################################################
        [Fact]
        public async Task Every_collection_ever_shared_is_counted_active_and_deleted_alike()
        {
            this.Collection("expiring2222", Now.AddDays(-5));
            this.Collection("byowner22222", Now.AddDays(-6));
            this.Collection("byadmin22222", Now.AddDays(-7));

            this.thisStore.Collections["expiring2222"] = this.thisStore.Collections["expiring2222"] with { DeleteAtUtc = Now, ViewCount = 40 };
            this.thisStore.Collections["byowner22222"] = this.thisStore.Collections["byowner22222"] with { ViewCount = 2 };
            this.thisStore.Collections["newest222222"] = this.thisStore.Collections["newest222222"] with { ViewCount = 5 };
            await this.thisStore.MarkDeletedAsync("byowner22222", CollectionDeletedReasons.Owner, Now);
            await this.thisStore.MarkDeletedAsync("byadmin22222", CollectionDeletedReasons.Administrator, Now);
            await this.thisStore.SetUnsharedAsync("middle222222", Now);

            CollectionListPage page = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None))!;

            Assert.Equal(new CollectionTotals(All: 6, Active: 3, NotShared: 1, Expired: 1, ByOwner: 1, ByAdministrator: 1, Captures: 3, Views: 47), page.Totals);
            Assert.Equal(3, page.Totals!.Deleted);
        }

        // ###########################################################################################
        // Owner request, 2026-11-29: "Maybe also some graphs showing created collections per day": every day of the range up to
        // today, a day with none at 0, a collection counted on the day it was first shared - a deleted one too - and one shared
        // before the range left out. A range not offered is the first.
        // ###########################################################################################
        [Fact]
        public async Task The_new_collections_are_counted_on_every_day_of_the_range()
        {
            this.Collection("deleted22222", Now.AddDays(-1));
            this.Collection("tooold222222", Now.AddDays(-40));
            await this.thisStore.MarkDeletedAsync("deleted22222", CollectionDeletedReasons.Owner, Now);

            CollectionListPage page = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None))!;
            DateOnly today = DateOnly.FromDateTime(Now.UtcDateTime);

            Assert.Equal(30, page.PerDay!.Count);
            Assert.Equal(today.AddDays(-29), page.PerDay[0].Day);
            Assert.Equal(new CollectionsOnDay(today, 0), page.PerDay[^1]);
            Assert.Equal(2, page.PerDay.Single(day => day.Day == today.AddDays(-1)).Count);
            Assert.Equal(1, page.PerDay.Single(day => day.Day == today.AddDays(-3)).Count);
            Assert.Equal(4, page.PerDay.Sum(day => day.Count));

            CollectionListPage year = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, days: 365))!;
            CollectionListPage odd = (await CollectionListFlows.ListForAsync(Administrator, this.thisStore, Now, CancellationToken.None, days: 31))!;

            Assert.Equal((365, 5), (year.PerDay!.Count, year.PerDay.Sum(day => day.Count)));
            Assert.Equal(30, odd.PerDay!.Count);
        }

        [Theory]
        [InlineData(null, 30)]
        [InlineData("90", 90)]
        [InlineData("365", 365)]
        [InlineData("31", 30)]
        [InlineData("-90", 30)]
        [InlineData("90x", 30)]
        public void The_range_asked_for_is_one_offered_or_the_first(string? asked, int days) =>
            Assert.Equal(days, CollectionListFlows.DaysOf(asked));

        // A collection deleted, or whose time is up - gone at once, before the hourly sweep marks it - is listed nowhere (code
        // review, 2026-11-27: listed until the sweep, linking to a page saying it was deleted). One whose sharing stopped is
        // still the administrator's to check.
        [Fact]
        public async Task A_collection_deleted_or_whose_time_is_up_is_not_listed()
        {
            await this.thisStore.MarkDeletedAsync("first2222222", CollectionDeletedReasons.Owner, Now);
            this.thisStore.Collections["newest222222"] = this.thisStore.Collections["newest222222"] with { DeleteAtUtc = Now };
            await this.thisStore.SetUnsharedAsync("middle222222", Now);

            Assert.Equal(["middle222222"], (await this.ListAsync(Administrator))!.Select(collection => collection.Id));
        }
    }
}
