using Avalonia;
using Avalonia.Media;
using Avalonia.Media.Immutable;
using CRT.Mobile.Data;

namespace CRT.Mobile.KiCad;

// ###########################################################################################
// ONE SCHEMATIC PICTURE'S TRACES - what a tap on it picks, and what it draws - by the desktop
// CRT's Schematics tab (TabSchematics.KiCad.Render.cs, .HitTest.cs), on a phone.
//
// WHAT IS DRAWN. The nets of the chosen component (by its pads on the first PCB) and the nets
// traced by a tap - "locked", the desktop calls them - on every picture of the board.
//   - On a side of the board, a traced net is drawn whole; a component's own nets only as far
//     as its copper runs before it reaches another component (NetGraph.Reach). The other side's
//     tracks and pours are drawn first, underneath, in the other side's colour; then this side's
//     pours, tracks, vias and pads. The chosen component's first pin is orange, framed black (the
//     owner's decision, 2026-11-17) - pin "1", else its first pad by number.
//   - On a sheet, each net's wires (SheetNets), in this side's colour - Orange while blank.
//
// WHAT A TAP PICKS (NetAt) - the phone's own rule, as a finger has no hover to show first what
// it would pick: the nearest piece of copper on this side - a pad, track, arc or via - or, on a
// sheet, the nearest net label or wire of a named net, within `reach` of the tap. A pour is
// never picked by a tap: a board's ground pour lies under most of it, and a tap there is meant
// for the picture, not for the ground net. A tap picks nothing of KiCad's "no net".
// ###########################################################################################
internal sealed class PictureTraces
{
    // How much wider than its copper a pad, track or via still counts, as the desktop's hover.
    private const double CopperSlack = 0.3;

    // A sheet's wires, in screen points.
    private const double WireWidth = 2.5;

    private readonly KiCadProject project;
    private readonly Calibration calibration;
    private readonly Size image;
    private readonly TraceColours colours;

    private PictureTraces(KiCadProject project, KiCadView view, Calibration calibration, Size image, TraceColours colours)
    {
        this.project = project;
        this.View = view;
        this.calibration = calibration;
        this.image = image;
        this.colours = colours;
        this.Bounds = view.IsPcb ? project.Pcbs[view.Source].WorldBounds : project.Sheets[view.Source].WorldBounds;
    }

    public KiCadView View { get; }

    public Rect Bounds { get; }

    // The traces of a picture `image` pixels large - null when it shows no KiCad view.
    public static PictureTraces? For(KiCadProject project, BoardFile board, SchematicRow schematic, Size image) =>
        project.ViewFor(schematic.Name, schematic.CadName) is { } view
            ? new PictureTraces(project, view, Calibration.For(board, schematic.Name), image, TraceColours.Of(schematic, isSheet: !view.IsPcb))
            : null;

    public Point ToImage(Point world) => this.calibration.ToImage(world, this.Bounds, this.image);

    private double ToImage(double length) => this.calibration.LengthOnImage(length, this.Bounds, this.image);

    // ---- A tap ----

    // The net nearest the picture pixel, within `reach` pixels - its normalised name.
    public string? NetAt(Point pixel, double reach) => this.View.IsPcb ? this.CopperNetAt(pixel, reach) : this.WireNetAt(pixel, reach);

    private string? CopperNetAt(Point pixel, double reach)
    {
        KiCadPcb pcb = this.project.Pcbs[this.View.Source];
        Point at = this.calibration.ToWorld(pixel, this.Bounds, this.image);
        double reachWorld = reach / Math.Max(1e-9, this.ToImage(1.0));
        string layer = this.View.Layer;

        string? best = null;
        double bestGap = double.MaxValue;

        void Consider(KiCadNet? net, double gap)
        {
            if (net is { IsNoNet: false } && net.NormalizedName.Trim() is { Length: > 0 } name && gap <= reachWorld && gap < bestGap)
                (best, bestGap) = (name, gap);
        }

        foreach (KiCadPad pad in pcb.Footprints.SelectMany(f => f.Pads))
        {
            if (pad.Center is { } center && NetGraph.ShowsOn(pad.Layers, layer))
                Consider(pad.Net, WorldGeometry.Distance(at, center) - ((Math.Max(pad.Size?.X ?? 0.5, pad.Size?.Y ?? 0.5) / 2) + PictureTraces.CopperSlack));
        }

        foreach (KiCadSegment segment in pcb.Segments)
        {
            if (segment.Start is { } start && segment.End is { } end && PictureTraces.IsOn(segment.Layer, layer))
                Consider(segment.Net, WorldGeometry.DistanceToSegment(at, start, end) - (((segment.Width ?? 0.25) / 2) + PictureTraces.CopperSlack));
        }

        foreach (KiCadArc arc in pcb.Arcs)
        {
            if (arc.Start is not { } start || arc.Mid is not { } mid || arc.End is not { } end || !PictureTraces.IsOn(arc.Layer, layer))
                continue;

            List<Point> points = WorldGeometry.ArcPoints(start, mid, end, 16);
            double distance = Enumerable.Range(0, points.Count - 1).Min(i => WorldGeometry.DistanceToSegment(at, points[i], points[i + 1]));
            Consider(arc.Net, distance - (((arc.Width ?? 0.25) / 2) + PictureTraces.CopperSlack));
        }

        foreach (KiCadVia via in pcb.Vias)
        {
            if (via.At is { } center && NetGraph.ShowsOn(via.Layers, layer))
                Consider(via.Net, WorldGeometry.Distance(at, center) - (((via.Size ?? 0.4) / 2) + PictureTraces.CopperSlack));
        }

        return best;
    }

    private string? WireNetAt(Point pixel, double reach)
    {
        KiCadSheet sheet = this.project.Sheets[this.View.Source];
        Dictionary<string, List<IReadOnlyList<Point>>> byNet = this.project.SheetNetIndex[this.View.Source];

        string? best = null;
        double bestDistance = double.MaxValue;

        void Consider(string name, double distance)
        {
            if (distance <= reach && distance < bestDistance)
                (best, bestDistance) = (name, distance);
        }

        foreach (SheetLabel label in sheet.NetLabels)
        {
            if (label.NormalizedText.Trim() is { Length: > 0 } name && label.At is { } anchor && byNet.ContainsKey(name))
                Consider(name, WorldGeometry.Distance(pixel, this.ToImage(anchor)));
        }

        foreach ((string name, List<IReadOnlyList<Point>> wires) in byNet)
        {
            foreach (IReadOnlyList<Point> wire in wires)
            {
                for (int i = 0; i + 1 < wire.Count; i++)
                    Consider(name, WorldGeometry.DistanceToSegment(pixel, this.ToImage(wire[i]), this.ToImage(wire[i + 1])));
            }
        }

        return best;
    }

    private static bool IsOn(string? elementLayer, string layer) => string.Equals(elementLayer?.Trim(), layer, StringComparison.OrdinalIgnoreCase);

    // ---- Drawing ----

    // `references`: the chosen component's label, or none; `locked`: the nets traced by a tap.
    public TraceDrawing Draw(IReadOnlySet<string> references, IReadOnlySet<string> locked)
    {
        var active = new HashSet<string>(this.project.NetsOf(references), StringComparer.OrdinalIgnoreCase);
        active.UnionWith(locked);

        if (!this.View.IsPcb)
            return this.DrawWires(active);

        if (active.Count == 0 && references.Count == 0)
            return TraceDrawing.Empty;

        return this.DrawCopper(references, locked, active);
    }

    private TraceDrawing DrawWires(HashSet<string> active)
    {
        Dictionary<string, List<IReadOnlyList<Point>>> byNet = this.project.SheetNetIndex[this.View.Source];
        var lines = new List<IReadOnlyList<Point>>();
        var drawn = new HashSet<IReadOnlyList<Point>>(ReferenceEqualityComparer.Instance);

        foreach (string net in active)
        {
            if (!byNet.TryGetValue(net, out List<IReadOnlyList<Point>>? wires))
                continue;

            foreach (IReadOnlyList<Point> wire in wires.Where(w => w.Count >= 2 && drawn.Add(w)))
                lines.Add(wire.Select(this.ToImage).ToList());
        }

        return lines.Count == 0
            ? TraceDrawing.Empty
            : new TraceDrawing([new LinesMark(lines, 0, PictureTraces.WireWidth, new ImmutableSolidColorBrush(this.colours.ThisSide, this.colours.ThisSideOpacity))]);
    }

    private TraceDrawing DrawCopper(IReadOnlySet<string> references, IReadOnlySet<string> locked, HashSet<string> active)
    {
        int pcbIndex = this.View.Source;
        KiCadPcb pcb = this.project.Pcbs[pcbIndex];

        var thisSide = new ImmutableSolidColorBrush(this.colours.ThisSide, this.colours.ThisSideOpacity);
        var thisZone = new ImmutableSolidColorBrush(this.colours.ThisSide, TraceColours.ZoneFill(this.colours.ThisSideOpacity));
        var otherSide = new ImmutableSolidColorBrush(this.colours.OtherSide, this.colours.OtherSideOpacity);
        var otherZone = new ImmutableSolidColorBrush(this.colours.OtherSide, TraceColours.ZoneFill(this.colours.OtherSideOpacity));

        var underneath = new Side(this, otherZone, otherSide);
        var onTop = new Side(this, thisZone, thisSide);
        var spots = new List<TraceMark>();

        foreach ((string id, string name) in pcb.Nets
                     .Where(net => !string.IsNullOrWhiteSpace(net.Id) && active.Contains(net.NormalizedName.Trim()))
                     .Select(net => (net.Id!.Trim(), net.NormalizedName.Trim()))
                     .Distinct())
        {
            if (!pcb.ByNetId.ContainsKey(id))
                continue;

            bool whole = locked.Contains(name);

            NetGraph other = this.project.GraphOf(pcbIndex, id, this.View.OtherLayer);
            underneath.Add(other, whole ? null : other.Reach(references));

            NetGraph own = this.project.GraphOf(pcbIndex, id, this.View.Layer);
            HashSet<int>? reached = whole ? null : own.Reach(references);
            onTop.Add(own, reached);

            for (int i = 0; i < own.Nodes.Count; i++)
            {
                if (reached is not null && !reached.Contains(i))
                    continue;

                if (own.Nodes[i].Kind == NodeKind.Via)
                {
                    (Point at, double diameter) = own.ViaOf(i);
                    double size = this.ToImage(diameter);
                    spots.Add(new PadMark(this.ToImage(at), size, size, 0, isRectangle: false, thisSide, framed: false));
                }
                else if (own.Nodes[i].Kind == NodeKind.Pad)
                {
                    spots.Add(this.PadMarkOf(own.PadOf(own.Nodes[i]), thisSide, framed: false));
                }
            }
        }

        // The chosen component's first pin, over everything.
        var firstPin = new ImmutableSolidColorBrush(Colors.Orange);

        foreach (KiCadFootprint footprint in pcb.Footprints.Where(f => f.Reference.Trim().Length > 0 && references.Contains(f.Reference.Trim())))
        {
            foreach (KiCadPad pad in footprint.Pads)
            {
                if (pad.Center is not null && NetGraph.ShowsOn(pad.Layers, this.View.Layer) && PictureTraces.IsFirstPin(footprint, pad, this.View.Layer))
                    spots.Add(this.PadMarkOf(pad, firstPin, framed: true));
            }
        }

        List<TraceMark> marks = [.. underneath.Marks(), .. onTop.Marks(), .. spots];
        return marks.Count == 0 ? TraceDrawing.Empty : new TraceDrawing(marks);
    }

    private PadMark PadMarkOf(KiCadPad pad, IImmutableBrush brush, bool framed) => new(
        this.ToImage(pad.Center!.Value),
        this.ToImage(pad.Size?.X ?? 1.2),
        this.ToImage(pad.Size?.Y ?? 1.2),
        PictureTraces.ScreenDegreesOf(pad.Rotation, this.calibration),
        PictureTraces.IsRectangular(pad.Shape),
        brush,
        framed);

    // KiCad turns a pad against the clock, Avalonia with it - and one mirror turns it back again
    // (the desktop's KiCadPadGeometry.ResolveScreenRotationDegrees).
    private static double ScreenDegreesOf(double degrees, Calibration calibration) =>
        double.IsFinite(degrees) ? (calibration.MirrorX ^ calibration.MirrorY ? degrees : -degrees) : 0.0;

    // rect, roundrect and trapezoid as rectangles; circle, oval and the rest as ellipses.
    internal static bool IsRectangular(string? shape) =>
        (shape?.Trim() ?? string.Empty) is var s &&
        (string.Equals(s, "rect", StringComparison.OrdinalIgnoreCase) ||
         string.Equals(s, "roundrect", StringComparison.OrdinalIgnoreCase) ||
         string.Equals(s, "trapezoid", StringComparison.OrdinalIgnoreCase));

    // Pin "1"; for a footprint with none on this side, its first pad by number ("2" before "10",
    // numbers before names) - the desktop's IsPrimaryPadForPin1Highlight.
    internal static bool IsFirstPin(KiCadFootprint footprint, KiCadPad pad, string layer)
    {
        string number = pad.Number?.Trim() ?? string.Empty;

        if (number.Length == 0)
            return false;

        if (number == "1")
            return true;

        List<string> shown = footprint.Pads
            .Where(p => p.Center is not null && NetGraph.ShowsOn(p.Layers, layer))
            .Select(p => p.Number?.Trim() ?? string.Empty)
            .Where(n => n.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (shown.Count == 0 || shown.Contains("1", StringComparer.OrdinalIgnoreCase))
            return false;

        return string.Equals(number, shown.Order(Comparer<string>.Create(PictureTraces.CompareDesignators)).First(), StringComparison.OrdinalIgnoreCase);
    }

    private static int CompareDesignators(string left, string right)
    {
        bool leftIsNumber = int.TryParse(left, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int leftNumber);
        bool rightIsNumber = int.TryParse(right, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int rightNumber);

        if (leftIsNumber && rightIsNumber)
            return leftNumber.CompareTo(rightNumber);

        if (leftIsNumber != rightIsNumber)
            return leftIsNumber ? -1 : 1;

        return StringComparer.OrdinalIgnoreCase.Compare(left, right);
    }

    // One side's pours and tracks, gathered over every net drawn: tracks by width, so each width is
    // one shape.
    private sealed class Side(PictureTraces picture, IImmutableBrush zoneFill, IImmutableBrush copper)
    {
        private readonly List<AreaMark> zones = [];
        private readonly SortedDictionary<double, List<IReadOnlyList<Point>>> linesByWidth = [];

        // `reached`: the nodes to draw, or null for all of them.
        public void Add(NetGraph graph, HashSet<int>? reached)
        {
            for (int i = 0; i < graph.Nodes.Count; i++)
            {
                if (reached is not null && !reached.Contains(i))
                    continue;

                switch (graph.Nodes[i].Kind)
                {
                    case NodeKind.Zone:
                        this.zones.Add(new AreaMark(
                            graph.ZoneOf(i).Select(p => (IReadOnlyList<Point>)p.Select(picture.ToImage).ToList()).ToList(),
                            zoneFill,
                            copper));
                        break;

                    case NodeKind.Segment:
                        (Point start, Point end, double width) = graph.SegmentOf(i);
                        this.LinesOf(width).Add([picture.ToImage(start), picture.ToImage(end)]);
                        break;

                    case NodeKind.Arc:
                        (Point arcStart, Point mid, Point arcEnd, double arcWidth) = graph.ArcOf(i);
                        this.LinesOf(arcWidth).Add(WorldGeometry.ArcPoints(arcStart, mid, arcEnd, 24).Select(picture.ToImage).ToList());
                        break;
                }
            }
        }

        public IEnumerable<TraceMark> Marks()
        {
            foreach (AreaMark zone in this.zones)
                yield return zone;

            foreach ((double width, List<IReadOnlyList<Point>> lines) in this.linesByWidth)
                yield return new LinesMark(lines, picture.ToImage(width), 1, copper);
        }

        private List<IReadOnlyList<Point>> LinesOf(double width)
        {
            double key = Math.Round(width, 6);

            if (!this.linesByWidth.TryGetValue(key, out List<IReadOnlyList<Point>>? lines))
                this.linesByWidth[key] = lines = [];

            return lines;
        }
    }
}
