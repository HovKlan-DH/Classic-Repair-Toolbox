using CRT.Server.Handlers.Collections;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // A short link to a deep capture as it is replayed (CollectionViewLinks; owner request, 2026-12-08: ""Copy link" on an opened deep
    // scan should link directly to the view (zoom level, time, selection etc.) ... save that as a short-link for the collection, so the
    // URL does not get cramped"). Anybody reading a page makes one, so these hold what is kept to a view written anew, of a capture the
    // page shows, and bounded per collection, per connection and per day.
    // ###########################################################################################
    public sealed class CollectionViewLinksTests
    {
        private static readonly DateTimeOffset Now = new(2026, 12, 8, 12, 0, 0, TimeSpan.Zero);

        private const string Site = "https://classic-repair-toolbox.dk";

        private const string Id = "k7mq3x9vbn2p";

        private const string Reader = "198.51.100.7";

        private static readonly string Recording = new('b', 64);

        private static readonly string Picture = new('a', 64);

        // As the page's script writes it (CollectionReplay.js, viewTextOf): JavaScript's numbers, a part of its time selected.
        private const string ScriptView = "timeDiv=5e-7; voltsDiv=1; trigger=0.3; edge=rising; triggerAt=0.000026; offset=1e-6; zero=0; selectFrom=-0.0001; selectTo=0.0002";

        private readonly FakeCollectionStore thisStore = new();

        private readonly CollectionViewLinkGate thisGate = new();

        private CollectionRecord Shared(string id = Id, DateTimeOffset? unshared = null)
        {
            var collection = new CollectionRecord(
                id, new string('f', 64), "Commodore 64", "250407", "PAL", "No picture", null, [], Now.AddDays(-1), Now.AddDays(-1), Now.AddYears(1),
                null, null,
                [
                    new CollectionImageRecord(new CollectionImageEntry(new string('c', 64), "U7", "12", null, null, null, null, null, null, Now), 800, 480),
                    new CollectionImageRecord(
                        new CollectionImageEntry(Picture, "U7", "13", null, null, null, null, null, null, Now) with { RecordingSha256 = Recording, RecordingView = null },
                        800, 480)
                ],
                2,
                UnsharedUtc: unshared);

            this.thisStore.Collections[id] = collection;
            return collection;
        }

        private Task<CollectionViewLinkOutcome> MakeAsync(string? recording = null, string? view = ScriptView, string id = Id, string? connection = Reader, DateTimeOffset? when = null) =>
            CollectionViewLinks.MakeAsync(
                id, new CollectionViewLinkRequest(recording ?? Recording, view), connection, this.thisGate, this.thisStore, when ?? Now, CancellationToken.None);

        // ###########################################################################################
        // What is kept is RecordingView's own text, written anew - whatever the script sent - and the part selected after it.
        // ###########################################################################################
        [Fact]
        public void A_view_is_kept_as_RecordingView_writes_it_with_its_selection()
        {
            string expected = RecordingView.TryRead(ScriptView)!.ToText() + "; selectFrom=-0.0001; selectTo=0.0002";

            Assert.Equal(expected, CollectionViewLinks.Canonical(ScriptView));

            // The same view sent again in other spellings is the same text, so the same link.
            Assert.Equal(expected, CollectionViewLinks.Canonical("timeDiv=5E-07;voltsDiv=1.0; trigger=0.30; edge=Rising; triggerAt=2.6e-5; offset=0.000001; zero=0; selectFrom=-1e-4; selectTo=2e-4"));
        }

        [Fact]
        public void Nothing_but_a_view_is_kept()
        {
            Assert.Null(CollectionViewLinks.Canonical(null));
            Assert.Null(CollectionViewLinks.Canonical("<script>alert(1)</script>"));
            Assert.Null(CollectionViewLinks.Canonical("timeDiv=5e-7"));
            Assert.Null(CollectionViewLinks.Canonical(ScriptView + new string(' ', CollectionViewLinks.MaximumViewLength)));

            // A selection backwards is none.
            string? read = CollectionViewLinks.Canonical("timeDiv=5e-7; voltsDiv=1; triggerAt=0; zero=0; selectFrom=0.0002; selectTo=-0.0001");
            Assert.NotNull(read);
            Assert.DoesNotContain("select", read, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void A_code_is_eight_of_its_own_letters()
        {
            for (int i = 0; i < 50; i++)
                Assert.True(CollectionViewLinks.IsCode(CollectionViewLinks.NewCode()));

            Assert.True(CollectionViewLinks.IsCode("abcd2345"));

            // No "l", "o", "0" or "1", nothing in capitals, nothing longer or shorter.
            foreach (string code in new[] { "abcd234l", "abcd234o", "abcd2340", "abcd2341", "ABCD2345", "abcd234", "abcd23456", "abcd/345", "" })
                Assert.False(CollectionViewLinks.IsCode(code), code);

            Assert.False(CollectionViewLinks.IsCode(null));
        }

        [Fact]
        public async Task A_view_of_a_deep_capture_on_a_shared_page_gets_a_link_and_the_same_view_the_same_link()
        {
            this.Shared();

            CollectionViewLinkOutcome made = await this.MakeAsync();
            CollectionViewLinkOutcome again = await this.MakeAsync(view: "timeDiv=5E-07; voltsDiv=1; trigger=0.3; edge=rising; triggerAt=2.6E-05; offset=1E-06; zero=0; selectFrom=-0.0001; selectTo=0.0002");
            CollectionViewLinkOutcome another = await this.MakeAsync(view: "timeDiv=1e-6; voltsDiv=1; trigger=0.3; triggerAt=0; zero=0");

            Assert.Equal(CollectionViewLinkVerdict.Made, made.Verdict);
            Assert.True(CollectionViewLinks.IsCode(made.Code));
            Assert.Equal(made.Code, again.Code);
            Assert.NotEqual(made.Code, another.Code);
            Assert.Equal(2, this.thisStore.ViewLinks.Count);

            Assert.Equal($"{Site}/collections/{Id}/v/{made.Code}", CollectionViewLinks.LinkOf(Site, Id, made.Code!));

            // Its recording kept in lower case, its view written anew.
            var kept = this.thisStore.ViewLinks.Single(link => link.Code == made.Code);
            Assert.Equal(Recording, kept.Recording);
            Assert.Equal(CollectionViewLinks.Canonical(ScriptView), kept.View);
        }

        // Only a recording the page shows - never its picture's checksum, another collection's, or one nobody but the administrator sees.
        [Fact]
        public async Task Only_a_deep_capture_everybody_sees_gets_a_link()
        {
            this.Shared();
            this.Shared("p2vbn9xk3qm7", unshared: Now.AddHours(-1));

            Assert.Equal(CollectionViewLinkVerdict.NotFound, (await this.MakeAsync(recording: Picture)).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.NotFound, (await this.MakeAsync(recording: new string('d', 64))).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.NotFound, (await this.MakeAsync(id: "nosuchone234")).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.NotFound, (await this.MakeAsync(id: "p2vbn9xk3qm7")).Verdict);

            this.thisStore.Collections[Id] = this.thisStore.Collections[Id] with { DeletedUtc = Now.AddMinutes(-1), DeletedReason = CollectionDeletedReasons.Owner };
            Assert.Equal(CollectionViewLinkVerdict.NotFound, (await this.MakeAsync()).Verdict);

            Assert.Empty(this.thisStore.ViewLinks);
        }

        [Fact]
        public async Task A_link_asked_with_no_checksum_or_no_view_is_refused()
        {
            this.Shared();

            Assert.Equal(CollectionViewLinkVerdict.Invalid, (await this.MakeAsync(recording: "not a checksum")).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.Invalid, (await this.MakeAsync(view: "nothing=1")).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.Invalid, (await this.MakeAsync(view: null)).Verdict);

            Assert.Empty(this.thisStore.ViewLinks);
        }

        // A collection keeps at most so many - and a link refused so is not counted against the connection.
        [Fact]
        public async Task A_collection_keeps_at_most_its_number_of_links()
        {
            this.Shared();

            for (int i = 0; i < CollectionViewLinks.MaximumPerCollection; i++)
                this.thisStore.ViewLinks.Add(($"code{i:0000}", Id, Recording, "view", $"hash{i}", Now));

            for (int i = 0; i < CollectionViewLinks.MaximumPerConnectionPerDay + 5; i++)
                Assert.Equal(CollectionViewLinkVerdict.Full, (await this.MakeAsync()).Verdict);

            // Room again, and the connection's day not spent by the refusals.
            this.thisStore.ViewLinks.RemoveAt(0);
            Assert.Equal(CollectionViewLinkVerdict.Made, (await this.MakeAsync()).Verdict);
        }

        [Fact]
        public async Task A_connection_makes_at_most_its_number_of_links_a_day()
        {
            this.Shared();

            for (int i = 0; i < CollectionViewLinks.MaximumPerConnectionPerDay; i++)
            {
                CollectionViewLinkOutcome made = await this.MakeAsync(view: $"timeDiv=5e-7; voltsDiv=1; triggerAt={i}e-9; zero=0", when: Now.AddSeconds(i));
                Assert.Equal(CollectionViewLinkVerdict.Made, made.Verdict);
            }

            Assert.Equal(CollectionViewLinkVerdict.NoMoreToday, (await this.MakeAsync(when: Now.AddMinutes(10))).Verdict);

            // Another connection still may, and this one again a day later.
            Assert.Equal(CollectionViewLinkVerdict.Made, (await this.MakeAsync(connection: "203.0.113.9", when: Now.AddMinutes(10))).Verdict);
            Assert.Equal(CollectionViewLinkVerdict.Made, (await this.MakeAsync(when: Now.AddDays(1).AddMinutes(10))).Verdict);
        }

        // The very view asked for again is the link it has - nothing new is stored, so none of the day's allowance is spent (code
        // review loop, 2026-12-09: "Copy link" pressed on one view 200 times left the reader no new link that day, and a view many
        // readers copy spent everybody's) - and it is answered once the allowance is spent too (round 2, Security: refused, every
        // reader lost the links that were there).
        [Fact]
        public async Task The_same_view_asked_again_spends_none_of_the_days_links_and_is_answered_once_they_are_spent()
        {
            this.Shared();

            CollectionViewLinkOutcome first = await this.MakeAsync(when: Now);

            for (int i = 0; i <= CollectionViewLinks.MaximumPerConnectionPerDay; i++)
            {
                Assert.Equal(first.Code, (await this.MakeAsync(when: Now.AddSeconds(i))).Code);
            }

            for (int i = 1; i < CollectionViewLinks.MaximumPerConnectionPerDay; i++)
            {
                CollectionViewLinkOutcome made = await this.MakeAsync(view: $"timeDiv=5e-7; voltsDiv=1; triggerAt={i}e-9; zero=0", when: Now.AddMinutes(1));
                Assert.Equal(CollectionViewLinkVerdict.Made, made.Verdict);
            }

            Assert.Equal(
                CollectionViewLinkVerdict.NoMoreToday,
                (await this.MakeAsync(view: "timeDiv=1e-6; voltsDiv=1; trigger=0.3; triggerAt=0; zero=0", when: Now.AddMinutes(10))).Verdict);

            CollectionViewLinkOutcome again = await this.MakeAsync(when: Now.AddMinutes(10));
            Assert.Equal((CollectionViewLinkVerdict.Made, first.Code), (again.Verdict, again.Code));
        }

        [Fact]
        public void Everybody_together_makes_at_most_so_many_links_a_day()
        {
            int connections = CollectionViewLinks.MaximumPerDay / CollectionViewLinks.MaximumPerConnectionPerDay;

            for (int c = 0; c < connections; c++)
            {
                for (int i = 0; i < CollectionViewLinks.MaximumPerConnectionPerDay; i++)
                    Assert.True(this.thisGate.TryTake($"10.0.{c}.1", Now));
            }

            Assert.False(this.thisGate.TryTake("10.9.9.9", Now));
            Assert.True(this.thisGate.TryTake("10.9.9.9", Now.AddDays(1).AddSeconds(1)));
        }

        // ###########################################################################################
        // A link followed: on to the page with its capture open, the code with it for the script - or the page alone once the capture is
        // gone from it. Nothing of a collection nobody but the administrator sees.
        // ###########################################################################################
        [Fact]
        public async Task A_link_leads_to_its_capture_open_with_its_view()
        {
            CollectionRecord collection = this.Shared();
            string code = (await this.MakeAsync()).Code!;

            var found = await CollectionViewLinks.FindAsync(Id, code, this.thisStore, Now, CancellationToken.None);

            Assert.NotNull(found);
            Assert.Equal(new CollectionViewLinkTarget(Recording, CollectionViewLinks.Canonical(ScriptView)!), found.Value.Target);

            string anchor = CollectionRules.AnchorsOf(collection.Images.Select(image => image.Entry).ToList())[1];
            Assert.Equal(anchor, found.Value.Anchor);
            Assert.Equal($"/collections/{Id}?v={code}#view.{anchor}", CollectionViewLinks.TargetOf(Site, Id, code, anchor));
            Assert.Equal($"/collections/{Id}", CollectionViewLinks.TargetOf(Site, Id, code, null));

            // The capture taken off the page: the link leads to the page alone.
            this.thisStore.Collections[Id] = collection with { Images = [collection.Images[0]], ImageCount = 1 };
            Assert.Null((await CollectionViewLinks.FindAsync(Id, code, this.thisStore, Now, CancellationToken.None))!.Value.Anchor);
        }

        [Fact]
        public async Task A_link_of_a_collection_nobody_sees_leads_nowhere()
        {
            this.Shared();
            string code = (await this.MakeAsync()).Code!;

            Assert.Null(await CollectionViewLinks.FindAsync(Id, "abcd2345", this.thisStore, Now, CancellationToken.None));
            Assert.Null(await CollectionViewLinks.FindAsync(Id, "../../etc", this.thisStore, Now, CancellationToken.None));
            Assert.Null(await CollectionViewLinks.FindAsync("p2vbn9xk3qm7", code, this.thisStore, Now, CancellationToken.None));

            // Its sharing stopped, and its time up.
            this.thisStore.Collections[Id] = this.thisStore.Collections[Id] with { UnsharedUtc = Now.AddHours(-1) };
            Assert.Null(await CollectionViewLinks.FindAsync(Id, code, this.thisStore, Now, CancellationToken.None));

            this.thisStore.Collections[Id] = this.thisStore.Collections[Id] with { UnsharedUtc = null };
            Assert.Null(await CollectionViewLinks.FindAsync(Id, code, this.thisStore, Now.AddYears(2), CancellationToken.None));
        }
    }
}
