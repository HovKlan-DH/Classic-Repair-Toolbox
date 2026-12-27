using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // Loads and caches raw KiCad files, then builds a schematic net-path index so the Schematics tab
    // can highlight both PCB copper and schematic wire geometry quickly.
    // ###########################################################################################
    internal static class KiCadProjectLoader
    {
        // How many parsed boards are kept - a parsed board runs to tens of megabytes. Four, like the
        // Schematics tab's render caches: enough to go back and forth between a few boards.
        internal const int CachedProjectCount = 4;

        // ###########################################################################################
        // The parsed projects, by their set of files, at those files' write times (code review,
        // 2026-10-13). It was a plain static Dictionary keyed by files AND times: written from pool
        // threads with no lock, never trimmed - one more whole parsed board for every board shown and
        // every time its files changed. StampedLruCache locks, keeps one parse per set of files, and
        // at most CachedProjectCount of them.
        // ###########################################################################################
        private static readonly StampedLruCache<KiCadProjectBundle?> thisRawCache =
            new(CachedProjectCount, StringComparer.OrdinalIgnoreCase);

        // ###########################################################################################
        // Loads modern raw KiCad files directly from disk and converts them into a normalized project bundle.
        //
        // `cancellationToken` is the board load's: the next board switch cancels a load still
        // reading (TabSchematics.LoadKiCadProjectForCurrentBoardAsync), and a cancelled load
        // caches nothing and returns null.
        // ###########################################################################################
        public static async Task<KiCadProjectBundle?> LoadRawAsync(
            IReadOnlyList<string> rawPaths,
            string hardwareName = "",
            string boardName = "",
            CancellationToken cancellationToken = default)
        {
            // An asker gone already starts no parse at all.
            if (cancellationToken.IsCancellationRequested)
            {
                return null;
            }

            var existingPaths = rawPaths
                .Where(path => !string.IsNullOrWhiteSpace(path))
                .Select(Path.GetFullPath)
                .Where(File.Exists)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (existingPaths.Count == 0)
            {
                return null;
            }

            string cacheKey = string.Join("\u001E", existingPaths);
            string cacheStamp = string.Join(
                "\u001E",
                existingPaths.Select(path =>
                    File.GetLastWriteTimeUtc(path).Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture)));

            if (KiCadProjectLoader.thisRawCache.TryGet(cacheKey, cacheStamp, out var cached))
            {
                return cached;
            }

            // ###########################################################################################
            // *** TWO ASKING AT ONCE SHARE ONE PARSE (2026-11-16, performance walkthrough). *** The "Schematics" tab and
            // the "Contribute" tab's readers (Board status, a component's pins, the pictures' views) each parsed the
            // whole project when they asked before the first parse was cached - a board shown on the "Contribute" tab
            // parsed it twice. A load under way is joined; each asker stops waiting for itself alone, and the load
            // itself is stopped only once nobody waits for it any more - a board switch still stops a parse nobody
            // wants (SharedLoad).
            // ###########################################################################################
            string loadKey = cacheKey + "\u001F" + cacheStamp;
            SharedLoad load;

            lock (KiCadProjectLoader.thisLoadingGate)
            {
                if (!KiCadProjectLoader.thisLoading.TryGetValue(loadKey, out load!))
                {
                    var stop = new CancellationTokenSource();
                    load = new SharedLoad(stop, Task.Run(() => KiCadProjectLoader.LoadAndCacheAsync(existingPaths, hardwareName, boardName, cacheKey, cacheStamp, stop.Token)));
                    KiCadProjectLoader.thisLoading[loadKey] = load;
                    KiCadProjectLoader.thisLoadsStarted++;

                    SharedLoad started = load;
                    _ = load.Task.ContinueWith(_ => KiCadProjectLoader.Forget(loadKey, started), TaskScheduler.Default);
                }

                load.Waiting++;
            }

            try
            {
                // *** WaitAsync HANDS BACK A TASK ALREADY DONE WHATEVER THE TOKEN SAYS (CI, 2026-11-25). *** A small
                // project parsed before the wait began answered an asker that had stopped waiting - 2 of 6,000 such
                // askers in a stress run - so the token is asked once more after it.
                KiCadProjectBundle? bundle = await load.Task.WaitAsync(cancellationToken).ConfigureAwait(false);
                return cancellationToken.IsCancellationRequested ? null : bundle;
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                CrtLog.Info($"KiCad load stopped - another board was chosen: [{string.Join("], [", existingPaths)}]");
                return null;
            }
            finally
            {
                lock (KiCadProjectLoader.thisLoadingGate)
                {
                    if (--load.Waiting == 0 && !load.Task.IsCompleted)
                    {
                        load.Stop.Cancel();
                        KiCadProjectLoader.Forget(loadKey, load);
                    }
                }
            }
        }

        // A load under way, how many wait for it, and how it is stopped.
        private sealed class SharedLoad(CancellationTokenSource stop, Task<KiCadProjectBundle?> task)
        {
            public CancellationTokenSource Stop { get; } = stop;

            public Task<KiCadProjectBundle?> Task { get; } = task;

            public int Waiting { get; set; }
        }

        private static readonly object thisLoadingGate = new();

        private static readonly Dictionary<string, SharedLoad> thisLoading = new(StringComparer.OrdinalIgnoreCase);

        private static int thisLoadsStarted;

        // How many parses have been started - for the tests.
        internal static int LoadsStartedForTests
        {
            get
            {
                lock (KiCadProjectLoader.thisLoadingGate)
                {
                    return KiCadProjectLoader.thisLoadsStarted;
                }
            }
        }

        // A load no longer to be joined - only while it is still the one under `key`.
        private static void Forget(string key, SharedLoad load)
        {
            lock (KiCadProjectLoader.thisLoadingGate)
            {
                if (KiCadProjectLoader.thisLoading.TryGetValue(key, out SharedLoad? known) && ReferenceEquals(known, load))
                {
                    KiCadProjectLoader.thisLoading.Remove(key);
                }
            }
        }

        // The parse itself, its result cached - none when it is stopped.
        private static async Task<KiCadProjectBundle?> LoadAndCacheAsync(
            List<string> existingPaths,
            string hardwareName,
            string boardName,
            string cacheKey,
            string cacheStamp,
            CancellationToken cancellationToken)
        {
            try
            {
                var root = await KiCadRawProjectLoader.LoadAsync(existingPaths, hardwareName, boardName, cancellationToken).ConfigureAwait(false);

                // A WARNING, never an error (code review, 2026-11-08): CRT's CRIT lines raise the "Something went wrong"
                // card, and nobody can mend a published board's KiCad data - a draft's the Contribute tab says itself
                // (BoardKiCadFacts.Read). Logger.Warning before the loader moved to CRT.Data.
                if (root == null || (root.Pcb.Count == 0 && root.Schematics.Count == 0))
                {
                    CrtLog.Warning($"Raw KiCad files could not be loaded: [{string.Join("], [", existingPaths)}]");
                    KiCadProjectLoader.thisRawCache.Store(cacheKey, cacheStamp, null);
                    return null;
                }

                cancellationToken.ThrowIfCancellationRequested();

                var bundle = new KiCadProjectBundle
                {
                    Root = root,
                    SchematicNetPathIndexBySchematicIndex =
                        KiCadProjectLoader.BuildSchematicNetPathIndex(root.Schematics)
                };

                KiCadProjectLoader.thisRawCache.Store(cacheKey, cacheStamp, bundle);

                return bundle;
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                // Nobody waits for it any more - each who did said so as they stopped.
                return null;
            }
            catch (Exception ex)
            {
                CrtLog.Warning($"Failed to load raw KiCad files [{string.Join("], [", existingPaths)}] - [{ex}]");
                KiCadProjectLoader.thisRawCache.Store(cacheKey, cacheStamp, null);
                return null;
            }
        }

        // ###########################################################################################
        // Builds a per-schematic lookup of normalized net names to connected wire/polyline paths.
        // The MVP logic seeds paths from labels touching a path and then floods through endpoint-
        // connected paths. This is sufficient for most KiCad sheets that use standard labels.
        // ###########################################################################################
        private static Dictionary<int, Dictionary<string, List<KiCadResolvedPath>>> BuildSchematicNetPathIndex(
            IReadOnlyList<KiCadSchematic> schematics)
        {
            var result = new Dictionary<int, Dictionary<string, List<KiCadResolvedPath>>>();

            for (int schematicIndex = 0; schematicIndex < schematics.Count; schematicIndex++)
            {
                var schematic = schematics[schematicIndex];

                var sourcePaths = schematic.Wires
                    .Concat(schematic.Polylines)
                    .Where(path => path.Points.Count >= 2)
                    .Select(path => new IndexedPath
                    {
                        Points = path.Points
                            .Select(point => new KiCadPoint2D
                            {
                                X = point.X,
                                Y = point.Y
                            })
                            .ToList()
                    })
                    .ToList();

                if (sourcePaths.Count == 0)
                {
                    result[schematicIndex] =
                        new Dictionary<string, List<KiCadResolvedPath>>(StringComparer.OrdinalIgnoreCase);
                    continue;
                }

                // ###########################################################################################
                // *** EACH RUN OF WIRES WORKED OUT ONCE, AND EACH NET TAKES A RUN ONCE (code review, 2026-12-07,
                // Security). *** Every label flooded the run it touches and copied each wire of it again, and every two
                // wires ending at one point were linked to each other: a sheet's hundred GND symbols on a run of a
                // thousand wires held a hundred thousand copies, a star of wires at one point a link per pair - and a
                // KiCad file is anybody's once it is published. The runs are the groups of wires joined end to end
                // (EndpointRuns); a net holds the wires of every run a label of it touches, each wire once, one
                // KiCadResolvedPath per wire for every net that has it (aliases share them already).
                // ###########################################################################################
                List<List<int>> runs = KiCadProjectLoader.EndpointRuns(sourcePaths, out int[] runOf);
                var resolved = new KiCadResolvedPath?[sourcePaths.Count];
                var runsTakenByNet = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);
                var indexByNet = new Dictionary<string, List<KiCadResolvedPath>>(StringComparer.OrdinalIgnoreCase);

                foreach (var label in KiCadProjectLoader.EnumerateNetLabels(schematic))
                {
                    string normalizedText = label.NormalizedText?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(normalizedText) || label.At == null)
                    {
                        continue;
                    }

                    var seedPathIndexes = new List<int>();

                    for (int i = 0; i < sourcePaths.Count; i++)
                    {
                        if (KiCadProjectLoader.PathContainsPoint(
                            sourcePaths[i].Points,
                            label.At.X,
                            label.At.Y,
                            0.35))
                        {
                            seedPathIndexes.Add(i);
                        }
                    }

                    if (seedPathIndexes.Count == 0)
                    {
                        continue;
                    }

                    if (!indexByNet.TryGetValue(normalizedText, out var targetList))
                    {
                        targetList = new List<KiCadResolvedPath>();
                        indexByNet[normalizedText] = targetList;
                        runsTakenByNet[normalizedText] = [];
                    }

                    HashSet<int> runsTaken = runsTakenByNet[normalizedText];

                    foreach (int seed in seedPathIndexes)
                    {
                        if (!runsTaken.Add(runOf[seed]))
                        {
                            continue;
                        }

                        foreach (int member in runs[runOf[seed]])
                        {
                            targetList.Add(resolved[member] ??= new KiCadResolvedPath
                            {
                                Points = sourcePaths[member].Points
                                    .Select(point => new KiCadPoint2D
                                    {
                                        X = point.X,
                                        Y = point.Y
                                    })
                                    .ToList()
                            });
                        }
                    }
                }

                result[schematicIndex] = indexByNet;
            }

            KiCadProjectLoader.ApplyCrossSheetAliases(schematics, result);

            return result;
        }

        // ###########################################################################################
        // Registers each sheet's already-resolved wires under the OTHER names the same net answers
        // to elsewhere in the hierarchy (owner report, 2026-09-24).
        //
        // *** THE REPORTED BUG. *** Selecting a component reads net names off the PCB pads, but a
        // hierarchical design renames a net at every sheet boundary - the C128's userport sheet
        // draws "CNT1" while the PCB calls that copper "/I{slash}O/Serial Bus/CNT". The lookup
        // missed, so selecting CN9 highlighted nothing for those two pins while hovering them still
        // worked (hover hit-tests geometry and never does this lookup).
        //
        // The alias table is built by KiCadSheetNetAliases, which is where the rules and the
        // ambiguity guards live. This method only applies it, and applies it to the SAME
        // KiCadResolvedPath instances the sheet already holds - the alias is another way to ask for
        // one net, not a second copy of its geometry.
        //
        // AN ALIAS NEVER REPLACES A REAL LABEL. A sheet that genuinely draws the alias name keeps
        // its own wires for it; borrowing a name the sheet already uses would move a working
        // highlight onto the wrong wire, which is worse than the bug being fixed.
        // ###########################################################################################
        private static void ApplyCrossSheetAliases(
            IReadOnlyList<KiCadSchematic> schematics,
            Dictionary<int, Dictionary<string, List<KiCadResolvedPath>>> result)
        {
            Dictionary<int, Dictionary<string, string>> aliasesBySheet;

            try
            {
                aliasesBySheet = Handlers.Geometry.KiCadSheetNetAliases.Build(schematics);
            }
            catch (Exception ex)
            {
                // A malformed hierarchy must not cost the whole overlay - without aliases the app
                // behaves exactly as it did before this was added.
                CrtLog.Warning($"Could not build KiCad cross-sheet net aliases - [{ex.Message}]");
                return;
            }

            foreach (var (schematicIndex, aliases) in aliasesBySheet)
            {
                if (!result.TryGetValue(schematicIndex, out var indexByNet))
                {
                    continue;
                }

                foreach (var (alias, ownName) in aliases)
                {
                    // Emptied by the builder when two nets claimed one alias on this sheet.
                    if (string.IsNullOrWhiteSpace(ownName))
                    {
                        continue;
                    }

                    if (indexByNet.ContainsKey(alias))
                    {
                        continue;
                    }

                    if (indexByNet.TryGetValue(ownName, out var paths) && paths.Count > 0)
                    {
                        indexByNet[alias] = paths;
                    }
                }
            }
        }

        // ###########################################################################################
        // The runs of paths joined end to end - paths sharing exact or near-exact endpoints, and what those join in turn
        // - as lists of path indexes in ascending order, and each path's run (`runOf`). One pass of union-find: the
        // paths of an endpoint's bucket are joined to its first, never every pair (code review, 2026-12-07).
        // ###########################################################################################
        private static List<List<int>> EndpointRuns(IReadOnlyList<IndexedPath> paths, out int[] runOf)
        {
            const double endpointTolerance = 0.02;

            var parent = new int[paths.Count];
            for (int i = 0; i < paths.Count; i++)
            {
                parent[i] = i;
            }

            int Root(int path)
            {
                while (parent[path] != path)
                {
                    parent[path] = parent[parent[path]];
                    path = parent[path];
                }

                return path;
            }

            var endpointBuckets = new Dictionary<string, List<int>>(StringComparer.Ordinal);

            for (int i = 0; i < paths.Count; i++)
            {
                var first = paths[i].Points.First();
                var last = paths[i].Points.Last();

                KiCadProjectLoader.AddEndpointBucket(
                    endpointBuckets,
                    KiCadProjectLoader.MakePointKey(first.X, first.Y, endpointTolerance),
                    i);

                KiCadProjectLoader.AddEndpointBucket(
                    endpointBuckets,
                    KiCadProjectLoader.MakePointKey(last.X, last.Y, endpointTolerance),
                    i);
            }

            foreach (var bucket in endpointBuckets.Values)
            {
                for (int i = 1; i < bucket.Count; i++)
                {
                    int first = Root(bucket[0]);
                    int other = Root(bucket[i]);

                    if (first != other)
                    {
                        parent[Math.Max(first, other)] = Math.Min(first, other);
                    }
                }
            }

            runOf = new int[paths.Count];
            var runs = new List<List<int>>();
            var runByRoot = new Dictionary<int, int>();

            for (int i = 0; i < paths.Count; i++)
            {
                int root = Root(i);

                if (!runByRoot.TryGetValue(root, out int run))
                {
                    run = runs.Count;
                    runByRoot[root] = run;
                    runs.Add([]);
                }

                runs[run].Add(i);
                runOf[i] = run;
            }

            return runs;
        }

        // ###########################################################################################
        // Returns all electrical label types that can identify a net on a schematic page.
        // ###########################################################################################
        private static IEnumerable<KiCadSchematicLabel> EnumerateNetLabels(KiCadSchematic schematic)
        {
            foreach (var item in schematic.Labels.Local)
            {
                yield return item;
            }

            foreach (var item in schematic.Labels.Global)
            {
                yield return item;
            }

            foreach (var item in schematic.Labels.Hierarchical)
            {
                yield return item;
            }

            // The rails: a sheet's +5V and GND are power symbols. Without them CRT found a name for 1,556 of the
            // Open128's 3,083 wires, and for none of its Power sheet's 221 (measured 2026-11-04).
            foreach (var item in schematic.Labels.Power)
            {
                yield return item;
            }
        }

        // ###########################################################################################
        // Returns true when the supplied point lies on any segment inside the given path.
        // ###########################################################################################
        private static bool PathContainsPoint(
            IReadOnlyList<KiCadPoint2D> points,
            double x,
            double y,
            double tolerance)
        {
            if (points.Count < 2)
            {
                return false;
            }

            for (int i = 0; i < points.Count - 1; i++)
            {
                double distance = KiCadProjectLoader.DistancePointToSegment(
                    x,
                    y,
                    points[i].X,
                    points[i].Y,
                    points[i + 1].X,
                    points[i + 1].Y);

                if (distance <= tolerance)
                {
                    return true;
                }
            }

            return false;
        }

        // ###########################################################################################
        // Returns the shortest distance between one point and one line segment.
        // ###########################################################################################
        private static double DistancePointToSegment(
            double px,
            double py,
            double x1,
            double y1,
            double x2,
            double y2)
        {
            double dx = x2 - x1;
            double dy = y2 - y1;

            if (Math.Abs(dx) < 1e-12 && Math.Abs(dy) < 1e-12)
            {
                double onlyDx = px - x1;
                double onlyDy = py - y1;
                return Math.Sqrt((onlyDx * onlyDx) + (onlyDy * onlyDy));
            }

            double t = (((px - x1) * dx) + ((py - y1) * dy)) / ((dx * dx) + (dy * dy));
            t = Math.Clamp(t, 0.0, 1.0);

            double cx = x1 + (t * dx);
            double cy = y1 + (t * dy);

            double ddx = px - cx;
            double ddy = py - cy;

            return Math.Sqrt((ddx * ddx) + (ddy * ddy));
        }

        // ###########################################################################################
        // Quantizes one point into a stable string key so near-identical coordinates collapse into
        // the same endpoint bucket.
        // ###########################################################################################
        private static string MakePointKey(double x, double y, double tolerance)
        {
            long qx = (long)Math.Round(x / tolerance, MidpointRounding.AwayFromZero);
            long qy = (long)Math.Round(y / tolerance, MidpointRounding.AwayFromZero);
            return $"{qx}:{qy}";
        }

        // ###########################################################################################
        // Adds one path index into the specified endpoint bucket.
        // ###########################################################################################
        private static void AddEndpointBucket(
            Dictionary<string, List<int>> buckets,
            string key,
            int pathIndex)
        {
            if (!buckets.TryGetValue(key, out var bucket))
            {
                bucket = new List<int>();
                buckets[key] = bucket;
            }

            bucket.Add(pathIndex);
        }

        private sealed class IndexedPath
        {
            public List<KiCadPoint2D> Points { get; init; } = new();
        }
    }
}