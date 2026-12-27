using CRT.Server.Configuration;
using CRT.Server.Handlers.Collections;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Where a component's file in "Component info" opens (CollectionFileLinks; owner request, 2026-11-29: "Also do show the other
    // information in component info window, like files and links for the component"): where the server's OWN data trees store its
    // bytes - stable first, then BETA - and nowhere for bytes neither holds. Nothing CRT sends becomes an address but a checksum.
    // ###########################################################################################
    public sealed class CollectionFileLinksTests : IDisposable
    {
        private readonly string thisRoot = Path.Combine(Path.GetTempPath(), "crt-file-links", Guid.NewGuid().ToString("N"));

        private readonly string thisStable;

        private readonly string thisBeta;

        public CollectionFileLinksTests()
        {
            this.thisStable = Path.Combine(this.thisRoot, "app-data-v4", "Data");
            this.thisBeta = Path.Combine(this.thisRoot, "app-data-v4-BETA", "Data");
        }

        public void Dispose()
        {
            if (Directory.Exists(this.thisRoot))
                Directory.Delete(this.thisRoot, recursive: true);
        }

        private void Store(string tree, string sha256, string name)
        {
            string path = Path.Combine(tree, DataTreeLayout.StoredFilePath(sha256, name));

            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, "bytes");
        }

        private CollectionFileLinks Links() =>
            CollectionFileLinks.Of(new ServerOptions
            {
                ProductionDataTreeRoot = this.thisStable,
                ProductionPublicDataBaseUrl = "https://classic-repair-toolbox.dk/app-data-v4/Data/",
                DataTreeRoot = this.thisBeta,
                PublicDataBaseUrl = "https://classic-repair-toolbox.dk/app-data-v4-BETA/Data"
            });

        [Fact]
        public void A_file_opens_from_the_stable_tree_then_from_BETA_and_from_neither_is_no_link()
        {
            string inBoth = new('1', 64), inBeta = new('2', 64), nowhere = new('3', 64);

            this.Store(this.thisStable, inBoth, "x.pdf");
            this.Store(this.thisBeta, inBoth, "x.pdf");
            this.Store(this.thisBeta, inBeta, "y.PDF");

            CollectionFileLinks links = this.Links();

            Assert.Equal($"https://classic-repair-toolbox.dk/app-data-v4/Data/Files/11/{inBoth}.pdf", links.UrlOf(new CollectionFile("Datasheet", "Datasheets/4164.pdf", inBoth)));
            Assert.Equal($"https://classic-repair-toolbox.dk/app-data-v4-BETA/Data/Files/22/{inBeta}.pdf", links.UrlOf(new CollectionFile("Notes", "Notes/y.PDF", inBeta)));
            Assert.Null(links.UrlOf(new CollectionFile("Draft only", "Notes/z.pdf", nowhere)));
        }

        // The checksum is a SHA-256 or no link at all; the extension what DataTreeLayout keeps of a name - so nothing sent leads out
        // of a tree. A service with no trees set links nothing.
        [Fact]
        public void Nothing_sent_but_a_checksum_becomes_an_address()
        {
            string sha = new('d', 64);

            this.Store(this.thisStable, sha, "x.pdf");

            CollectionFileLinks links = this.Links();

            Assert.Null(links.UrlOf(new CollectionFile("Up", "x.pdf", "../../../etc/passwd")));
            Assert.Null(links.UrlOf(new CollectionFile("Capitals", "x.pdf", sha.ToUpperInvariant())));
            Assert.Null(links.UrlOf(new CollectionFile("Other extension", "x/../../evil.pdf\\..", sha)));
            Assert.Null(CollectionFileLinks.Of(new ServerOptions()).UrlOf(new CollectionFile("Datasheet", "x.pdf", sha)));
        }

        // ###########################################################################################
        // Code-review loop, 2026-11-29, Security: every view looked for every file again - 30,000 looks on disk a view, for a
        // collection anybody can make. What the trees hold is kept KeptFor, by one answerer per set of trees for every view: a
        // file published meanwhile is linked once that time has passed.
        // ###########################################################################################
        [Fact]
        public void What_the_trees_hold_is_kept_a_few_minutes_for_every_view()
        {
            string sha = new('e', 64);
            var time = new MovingTime(new DateTimeOffset(2026, 11, 29, 12, 0, 0, TimeSpan.Zero));
            var links = new CollectionFileLinks([(this.thisStable, "https://classic-repair-toolbox.dk/app-data-v4/Data")], time);
            var file = new CollectionFile("Datasheet", "x.pdf", sha);

            Assert.Null(links.UrlOf(file));

            this.Store(this.thisStable, sha, "x.pdf");
            time.Now += CollectionFileLinks.KeptFor - TimeSpan.FromSeconds(1);

            Assert.Null(links.UrlOf(file));

            time.Now += TimeSpan.FromSeconds(2);

            Assert.Equal($"https://classic-repair-toolbox.dk/app-data-v4/Data/Files/ee/{sha}.pdf", links.UrlOf(file));

            // Every view of the service asks the same one.
            Assert.Same(this.Links(), this.Links());
        }

        // Full, the answers past their time go first, and the fresh ones stay (code review, 2026-11-29: cleared whole, a few
        // collections viewed in turn kept it empty).
        [Fact]
        public void Full_the_answers_past_their_time_go_first()
        {
            string old = new('a', 64), fresh = new('b', 64), other = new('c', 64);
            var time = new MovingTime(new DateTimeOffset(2026, 11, 29, 12, 0, 0, TimeSpan.Zero));
            var links = new CollectionFileLinks([(this.thisStable, "https://classic-repair-toolbox.dk/app-data-v4/Data")], time, keptAtMost: 3);

            Assert.Null(links.UrlOf(new CollectionFile("Old", "x.pdf", old)));
            Assert.Null(links.UrlOf(new CollectionFile("Other", "x.pdf", other)));

            time.Now += CollectionFileLinks.KeptFor + TimeSpan.FromSeconds(1);

            // The third answer fills it: the two past their time go, this one stays.
            Assert.Null(links.UrlOf(new CollectionFile("Fresh", "x.pdf", fresh)));

            this.Store(this.thisStable, old, "x.pdf");
            this.Store(this.thisStable, fresh, "x.pdf");

            Assert.NotNull(links.UrlOf(new CollectionFile("Old", "x.pdf", old)));
            Assert.Null(links.UrlOf(new CollectionFile("Fresh", "x.pdf", fresh)));
        }

        private sealed class MovingTime(DateTimeOffset now) : TimeProvider
        {
            public DateTimeOffset Now { get; set; } = now;

            public override DateTimeOffset GetUtcNow() => this.Now;
        }
    }
}
