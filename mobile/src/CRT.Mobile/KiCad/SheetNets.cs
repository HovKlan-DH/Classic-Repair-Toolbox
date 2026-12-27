using Avalonia;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// WHICH WIRES OF A SHEET ARE WHICH NET - the desktop CRT's KiCadProjectLoader.BuildSchematic-
// NetPathIndex and KiCadSheetNetAliases, rule for rule.
//
// A sheet's file names no net on a wire; its labels do. So the wires are grouped into runs -
// wires whose ends meet, within 0.02 mm - and a label (power symbols included) within 0.35 mm of
// a wire names that wire's whole run. A net may be several runs, each wire once.
//
// THE NAMES ACROSS SHEETS. A hierarchical design renames a net at every sheet boundary: the
// Open128's Userport sheet draws "CNT1" where its PCB says "CNT", because on the parent sheet the
// Userport sheet's CNT1 pin and the Serial Bus sheet's CNT pin share a wire. So on each parent,
// the wires are flooded from every child-sheet pin, and the names one run carries - its pins',
// and any label on it - become ALIASES of each other on the children: the Userport sheet's CNT1
// wires answer to "CNT" too. An alias is kept only when it is unambiguous - a child reaching a
// run through two differently named pins gives none, and two nets claiming one alias on a sheet
// lose it - since showing the wrong net is worse than showing none. An alias never replaces a
// name the sheet itself draws.
// ###########################################################################################
internal static class SheetNets
{
    private const double LabelReach = 0.35;
    private const double EndTolerance = 0.02;

    // For each sheet, by its index: every net name -> its wires (shared with its aliases).
    public static List<Dictionary<string, List<IReadOnlyList<Point>>>> Index(IReadOnlyList<KiCadSheet> sheets)
    {
        var result = new List<Dictionary<string, List<IReadOnlyList<Point>>>>();

        foreach (KiCadSheet sheet in sheets)
            result.Add(SheetNets.IndexOf(sheet));

        foreach ((int sheetIndex, Dictionary<string, string> aliases) in SheetNets.Aliases(sheets))
        {
            Dictionary<string, List<IReadOnlyList<Point>>> byNet = result[sheetIndex];

            foreach ((string alias, string ownName) in aliases)
            {
                if (string.IsNullOrWhiteSpace(ownName) || byNet.ContainsKey(alias))
                    continue;

                if (byNet.TryGetValue(ownName, out List<IReadOnlyList<Point>>? paths) && paths.Count > 0)
                    byNet[alias] = paths;
            }
        }

        return result;
    }

    private static Dictionary<string, List<IReadOnlyList<Point>>> IndexOf(KiCadSheet sheet)
    {
        var byNet = new Dictionary<string, List<IReadOnlyList<Point>>>(StringComparer.OrdinalIgnoreCase);
        List<IReadOnlyList<Point>> paths = sheet.Wires.Concat(sheet.Polylines).Where(p => p.Count >= 2).ToList();

        if (paths.Count == 0)
            return byNet;

        List<List<int>> runs = SheetNets.Runs(paths, out int[] runOf);
        var runsTaken = new Dictionary<string, HashSet<int>>(StringComparer.OrdinalIgnoreCase);

        foreach (SheetLabel label in sheet.NetLabels)
        {
            string name = label.NormalizedText.Trim();

            if (name.Length == 0 || label.At is not { } at)
                continue;

            var seeds = new List<int>();

            for (int i = 0; i < paths.Count; i++)
            {
                if (SheetNets.PathTouches(paths[i], at, SheetNets.LabelReach))
                    seeds.Add(i);
            }

            if (seeds.Count == 0)
                continue;

            if (!byNet.TryGetValue(name, out List<IReadOnlyList<Point>>? wires))
            {
                byNet[name] = wires = [];
                runsTaken[name] = [];
            }

            foreach (int seed in seeds)
            {
                if (runsTaken[name].Add(runOf[seed]))
                    wires.AddRange(runs[runOf[seed]].Select(member => paths[member]));
            }
        }

        return byNet;
    }

    // The runs of paths joined end to end, each path's run in `runOf` (one union-find pass).
    private static List<List<int>> Runs(IReadOnlyList<IReadOnlyList<Point>> paths, out int[] runOf)
    {
        var parent = new int[paths.Count];
        for (int i = 0; i < paths.Count; i++)
            parent[i] = i;

        int Root(int path)
        {
            while (parent[path] != path)
            {
                parent[path] = parent[parent[path]];
                path = parent[path];
            }

            return path;
        }

        var buckets = new Dictionary<(long, long), List<int>>();

        void File(Point end, int path)
        {
            var key = ((long)Math.Round(end.X / SheetNets.EndTolerance, MidpointRounding.AwayFromZero),
                       (long)Math.Round(end.Y / SheetNets.EndTolerance, MidpointRounding.AwayFromZero));

            if (!buckets.TryGetValue(key, out List<int>? bucket))
                buckets[key] = bucket = [];

            bucket.Add(path);
        }

        for (int i = 0; i < paths.Count; i++)
        {
            File(paths[i][0], i);
            File(paths[i][^1], i);
        }

        foreach (List<int> bucket in buckets.Values)
        {
            for (int i = 1; i < bucket.Count; i++)
            {
                int first = Root(bucket[0]);
                int other = Root(bucket[i]);

                if (first != other)
                    parent[Math.Max(first, other)] = Math.Min(first, other);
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
                runByRoot[root] = run = runs.Count;
                runs.Add([]);
            }

            runs[run].Add(i);
            runOf[i] = run;
        }

        return runs;
    }

    // ---- The names across sheets (the desktop's KiCadSheetNetAliases) ----

    // Sheet index -> (alias -> the sheet's own name for that net); an emptied own name is an
    // alias two nets claimed.
    private static Dictionary<int, Dictionary<string, string>> Aliases(IReadOnlyList<KiCadSheet> sheets)
    {
        var result = new Dictionary<int, Dictionary<string, string>>();
        var indexByFile = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        for (int i = 0; i < sheets.Count; i++)
        {
            string file = Path.GetFileName(sheets[i].FileName);

            if (!string.IsNullOrWhiteSpace(file))
                indexByFile.TryAdd(file, i);
        }

        foreach (KiCadSheet parent in sheets.Where(s => s.Children.Count > 0))
            SheetNets.AliasesOn(parent, indexByFile, result);

        return result;
    }

    private static void AliasesOn(KiCadSheet parent, Dictionary<string, int> indexByFile, Dictionary<int, Dictionary<string, string>> result)
    {
        List<IReadOnlyList<Point>> wires = parent.Wires.Concat(parent.Polylines).Where(p => p.Count >= 2).ToList();

        if (wires.Count == 0)
            return;

        var pins = new List<(int Child, string Name, Point At)>();

        foreach (ChildSheet child in parent.Children)
        {
            string file = Path.GetFileName((child.FileName ?? string.Empty).Replace('\\', '/'));

            if (string.IsNullOrWhiteSpace(file) || !indexByFile.TryGetValue(file, out int childIndex))
                continue;

            foreach (SheetPin pin in child.Pins)
            {
                if (pin.NormalizedName.Trim() is { Length: > 0 } name && pin.At is { } at)
                    pins.Add((childIndex, name, at));
            }
        }

        if (pins.Count == 0)
            return;

        var assigned = new bool[pins.Count];
        var ends = new WireEnds(wires);

        for (int seed = 0; seed < pins.Count; seed++)
        {
            if (assigned[seed])
                continue;

            List<IReadOnlyList<Point>> run = SheetNets.Flood(wires, ends, pins[seed].At);
            var onRun = new List<int>();

            for (int i = 0; i < pins.Count; i++)
            {
                if (!assigned[i] && SheetNets.RunTouches(run, pins[i].At))
                {
                    onRun.Add(i);
                    assigned[i] = true;
                }
            }

            if (onRun.Count == 0)
                continue;

            var names = new HashSet<string>(onRun.Select(i => pins[i].Name), StringComparer.OrdinalIgnoreCase);

            foreach (SheetLabel label in parent.Labels)
            {
                if (label.NormalizedText.Trim() is { Length: > 0 } text && label.At is { } at && SheetNets.RunTouches(run, at))
                    names.Add(text);
            }

            if (names.Count < 2)
                continue;

            foreach (IGrouping<int, int> group in onRun.GroupBy(i => pins[i].Child))
            {
                List<string> ownNames = group.Select(i => pins[i].Name).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

                // Ambiguous: this child reaches the run through two differently named pins.
                if (ownNames.Count != 1)
                    continue;

                string ownName = ownNames[0];

                if (!result.TryGetValue(group.Key, out Dictionary<string, string>? aliases))
                    result[group.Key] = aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                foreach (string alias in names)
                {
                    if (string.Equals(alias, ownName, StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (aliases.TryGetValue(alias, out string? existing))
                    {
                        if (!string.Equals(existing, ownName, StringComparison.OrdinalIgnoreCase))
                            aliases[alias] = string.Empty;

                        continue;
                    }

                    aliases[alias] = ownName;
                }
            }
        }
    }

    // The wires reached from a point, end to end, breadth first.
    private static List<IReadOnlyList<Point>> Flood(List<IReadOnlyList<Point>> wires, WireEnds ends, Point from)
    {
        var reached = new List<IReadOnlyList<Point>>();
        var used = new HashSet<int>();
        var asked = new HashSet<Point>();
        var points = new Queue<Point>();
        points.Enqueue(from);

        while (points.TryDequeue(out Point point))
        {
            if (!asked.Add(point))
                continue;

            foreach (int i in ends.Near(point))
            {
                if (!used.Add(i))
                    continue;

                reached.Add(wires[i]);
                points.Enqueue(wires[i][0]);
                points.Enqueue(wires[i][^1]);
            }
        }

        return reached;
    }

    // A point anywhere ALONG a wire of the run counts - a label sits mid-wire as often as at an end.
    private static bool RunTouches(List<IReadOnlyList<Point>> run, Point point) =>
        run.Any(wire => SheetNets.PathTouches(wire, point, SheetNets.LabelReach, square: true));

    // Whether a point is within `reach` of a path. `square`: the aliases' rule - an empty segment is
    // reached within `reach` across and down, not round.
    internal static bool PathTouches(IReadOnlyList<Point> path, Point point, double reach, bool square = false)
    {
        for (int i = 0; i + 1 < path.Count; i++)
        {
            Point a = path[i];
            Point b = path[i + 1];

            if (square && a == b)
            {
                if (Math.Abs(a.X - point.X) <= reach && Math.Abs(a.Y - point.Y) <= reach)
                    return true;

                continue;
            }

            if (WorldGeometry.DistanceToSegment(point, a, b) <= reach)
                return true;
        }

        return false;
    }

    // Each wire's two ends, filed by a square of the sheet twice the reach wide.
    private sealed class WireEnds
    {
        private const double Square = 2 * SheetNets.LabelReach;
        private readonly Dictionary<(long, long), List<(int Wire, Point End)>> bySquare = [];

        public WireEnds(List<IReadOnlyList<Point>> wires)
        {
            for (int i = 0; i < wires.Count; i++)
            {
                this.File(i, wires[i][0]);
                this.File(i, wires[i][^1]);
            }
        }

        public IEnumerable<int> Near(Point point)
        {
            (long column, long row) = WireEnds.SquareOf(point);

            for (int across = -1; across <= 1; across++)
            {
                for (int down = -1; down <= 1; down++)
                {
                    if (!this.bySquare.TryGetValue((unchecked(column + across), unchecked(row + down)), out var filed))
                        continue;

                    foreach ((int wire, Point end) in filed)
                    {
                        if (Math.Abs(point.X - end.X) <= SheetNets.LabelReach && Math.Abs(point.Y - end.Y) <= SheetNets.LabelReach)
                            yield return wire;
                    }
                }
            }
        }

        private void File(int wire, Point end)
        {
            (long, long) square = WireEnds.SquareOf(end);

            if (!this.bySquare.TryGetValue(square, out var filed))
                this.bySquare[square] = filed = [];

            filed.Add((wire, end));
        }

        private static (long, long) SquareOf(Point point) =>
            ((long)Math.Floor(point.X / WireEnds.Square), (long)Math.Floor(point.Y / WireEnds.Square));
    }
}
