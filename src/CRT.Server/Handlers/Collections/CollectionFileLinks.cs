using System.Collections.Concurrent;
using CRT.Server.Configuration;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // WHERE A COMPONENT'S FILE IN "COMPONENT INFO" IS OPENED (owner request, 2026-11-29: "Also do show the other information in
    // component info window, like files and links for the component"; server 18.3.0): CRT sends a file by its checksum and its
    // name (CollectionFile), and the server links it where ITS OWN data trees store those bytes - "Files/<ab>/<sha256>.<ext>",
    // the stable tree first, then BETA, at each tree's public address. A file neither holds - one only a draft has - is no link,
    // and the page leaves it out: nobody reading it could open it. Nothing CRT sends becomes an address but the checksum, which
    // is a SHA-256 or nothing, and the extension, which DataTreeLayout.StoredExtension keeps to letters and digits.
    //
    // *** WHAT THE TREES WERE FOUND TO HOLD IS KEPT A FEW MINUTES (code-review loop, 2026-11-29, Security): every view of a page
    // looked for each of its components' files in both trees again - 300 components listing 50 made-up checksums each, within
    // every limit, were 30,000 looks on disk at every view by anybody. *** So the service keeps ONE of these per set of trees
    // (Of), each answer for KeptFor - a file published meanwhile is linked that much later, one gone is a dead link that long -
    // and about KeptAtMost answers, those past their time let go of first when full. A collection lists at most
    // CollectionRules.MaximumFilesPerCollection different files, so a view it has to look all up for is 600 looks at most.
    // ###########################################################################################
    public sealed class CollectionFileLinks
    {
        public static readonly TimeSpan KeptFor = TimeSpan.FromMinutes(5);

        public const int KeptAtMost = 100_000;

        private static readonly ConcurrentDictionary<string, CollectionFileLinks> ForTrees = new(StringComparer.Ordinal);

        private readonly IReadOnlyList<(string Root, string BaseUrl)> thisTrees;

        private readonly TimeProvider thisTime;

        private readonly ConcurrentDictionary<string, (bool Holds, DateTimeOffset Until)> thisFound = new(StringComparer.Ordinal);

        private readonly int thisKeptAtMost;

        private readonly int thisCountedEvery;

        // Each tree: its "Data" folder on disk and the public address of that folder ("https://.../app-data-v4/Data").
        public CollectionFileLinks(IEnumerable<(string? Root, string? BaseUrl)> trees, TimeProvider? time = null, int keptAtMost = CollectionFileLinks.KeptAtMost)
        {
            ArgumentNullException.ThrowIfNull(trees);
            ArgumentOutOfRangeException.ThrowIfLessThan(keptAtMost, 1);

            this.thisTrees = trees
                .Where(tree => !string.IsNullOrWhiteSpace(tree.Root) && !string.IsNullOrWhiteSpace(tree.BaseUrl))
                .Select(tree => (tree.Root!, tree.BaseUrl!.TrimEnd('/')))
                .ToList();
            this.thisTime = time ?? TimeProvider.System;
            this.thisKeptAtMost = keptAtMost;
            this.thisCountedEvery = Math.Min(CollectionFileLinks.CountedEvery, keptAtMost);
        }

        // The service's trees: the stable one, then BETA - the same one for every view while the settings stand.
        public static CollectionFileLinks Of(ServerOptions options)
        {
            ArgumentNullException.ThrowIfNull(options);

            (string? Root, string? BaseUrl)[] trees =
            [
                (options.ProductionDataTreeRoot, options.ProductionPublicDataBaseUrl),
                (options.DataTreeRoot, options.PublicDataBaseUrl)
            ];

            return CollectionFileLinks.ForTrees.GetOrAdd(
                string.Join("\n", trees.Select(tree => $"{tree.Root}\t{tree.BaseUrl}")),
                _ => new CollectionFileLinks(trees));
        }

        public string? UrlOf(CollectionFile file)
        {
            ArgumentNullException.ThrowIfNull(file);

            if (!DataTreeLayout.IsSha256(file.Sha256))
                return null;

            string stored = DataTreeLayout.StoredFilePath(file.Sha256, file.FileName);

            foreach ((string root, string baseUrl) in this.thisTrees)
            {
                if (this.Holds(Path.Combine(root, stored)))
                    return $"{baseUrl}/{stored}";
            }

            return null;
        }

        private bool Holds(string path)
        {
            DateTimeOffset now = this.thisTime.GetUtcNow();

            if (this.thisFound.TryGetValue(path, out (bool Holds, DateTimeOffset Until) found) && found.Until > now)
                return found.Holds;

            bool holds = File.Exists(path);

            this.thisFound[path] = (holds, now + CollectionFileLinks.KeptFor);

            // Counted only every so often - a ConcurrentDictionary's Count takes all of its locks - and then the answers past their
            // time go first, all of them only when that is not enough (code review, 2026-11-29: cleared whole at once, a few
            // collections viewed in turn kept it empty).
            if (Interlocked.Increment(ref this.thisAddedSinceCounted) >= this.thisCountedEvery)
            {
                Interlocked.Exchange(ref this.thisAddedSinceCounted, 0);

                if (this.thisFound.Count >= this.thisKeptAtMost)
                {
                    foreach (KeyValuePair<string, (bool Holds, DateTimeOffset Until)> answer in this.thisFound)
                    {
                        if (answer.Value.Until <= now)
                            this.thisFound.TryRemove(answer);
                    }

                    if (this.thisFound.Count >= this.thisKeptAtMost)
                        this.thisFound.Clear();
                }
            }

            return holds;
        }

        private const int CountedEvery = 1_000;

        private int thisAddedSinceCounted;
    }
}
