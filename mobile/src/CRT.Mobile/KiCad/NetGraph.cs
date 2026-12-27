using Avalonia;

namespace CRT.Mobile.KiCad;

internal enum NodeKind
{
    Pad,
    Segment,
    Via,
    Arc,
    Zone,
}

// One piece of a net's copper on one side: `Index` into the PCB's list of its kind - for a pad,
// into PadRefs.
internal readonly record struct NetNode(NodeKind Kind, int Index);

// ###########################################################################################
// ONE NET'S COPPER ON ONE SIDE OF THE BOARD, AND WHAT TOUCHES WHAT - the desktop CRT's
// KiCadNetGraphBuilder, so a tapped component's traces run as far as the desktop's do.
//
// The pieces are the net's pads, vias and zones that show on the side ("*.Cu" shows on both)
// and its tracks and arcs on the side's own copper. Two pieces touch when they come within
// their half widths and 0.05 mm of each other - track to track, pad to track and to via, via to
// track, arc to track, pad and via, and a zone to anything inside or at its edge.
//
// Reach is what a component's copper runs to: from its pads, through what touches, stopping at
// the pads of any other component - so the trace ends at the next part, as on the desktop. The
// touches are worked out the first time Reach is asked, as a net drawn whole needs none.
// ###########################################################################################
internal sealed class NetGraph
{
    private const double Slack = 0.05;

    private readonly KiCadPcb pcb;
    private List<int>[]? neighbours;

    public NetGraph(KiCadPcb pcb, NetElements elements, string layer)
    {
        this.pcb = pcb;

        foreach ((int footprint, int pad) in elements.Pads)
        {
            KiCadPad padRow = pcb.Footprints[footprint].Pads[pad];

            if (padRow.Center is not null && NetGraph.ShowsOn(padRow.Layers, layer))
            {
                this.Nodes.Add(new NetNode(NodeKind.Pad, this.PadRefs.Count));
                this.PadRefs.Add((footprint, pad));
            }
        }

        foreach (int i in elements.Segments)
        {
            KiCadSegment segment = pcb.Segments[i];

            if (segment.Start is not null && segment.End is not null && string.Equals(segment.Layer?.Trim(), layer, StringComparison.OrdinalIgnoreCase))
                this.Nodes.Add(new NetNode(NodeKind.Segment, i));
        }

        foreach (int i in elements.Vias)
        {
            if (pcb.Vias[i].At is not null && NetGraph.ShowsOn(pcb.Vias[i].Layers, layer))
                this.Nodes.Add(new NetNode(NodeKind.Via, i));
        }

        foreach (int i in elements.Arcs)
        {
            KiCadArc arc = pcb.Arcs[i];

            if (arc.Start is not null && arc.Mid is not null && arc.End is not null && string.Equals(arc.Layer?.Trim(), layer, StringComparison.OrdinalIgnoreCase))
                this.Nodes.Add(new NetNode(NodeKind.Arc, i));
        }

        foreach (int i in elements.Zones)
        {
            KiCadZone zone = pcb.Zones[i];
            Rect bounds = WorldGeometry.BoundsOf(zone.Polygons.SelectMany(p => p));

            if (NetGraph.ShowsOn(zone.Layers, layer) && zone.Polygons.Count > 0 && bounds.Width > 0 && bounds.Height > 0)
                this.Nodes.Add(new NetNode(NodeKind.Zone, i));
        }
    }

    public List<NetNode> Nodes { get; } = [];

    // The pads, as (footprint, pad) of the PCB.
    public List<(int Footprint, int Pad)> PadRefs { get; } = [];

    // A pad, via or zone on these layers shows on `layer`: on it, on every copper layer, or on
    // none named (the desktop's KiCadLayerGeometry.IsPointVisibleOnSide).
    public static bool ShowsOn(IReadOnlyList<string> layers, string layer)
    {
        foreach (string named in layers.Where(l => !string.IsNullOrWhiteSpace(l)).Select(l => l.Trim()))
        {
            if (string.Equals(named, layer, StringComparison.OrdinalIgnoreCase) || string.Equals(named, "*.Cu", StringComparison.OrdinalIgnoreCase))
                return true;
        }

        return layers.Count == 0;
    }

    public KiCadPad PadOf(NetNode node) => this.pcb.Footprints[this.PadRefs[node.Index].Footprint].Pads[this.PadRefs[node.Index].Pad];

    public string ReferenceOf(NetNode node) => this.pcb.Footprints[this.PadRefs[node.Index].Footprint].Reference.Trim();

    // The pieces the components labelled `references` reach, by node number.
    public HashSet<int> Reach(IReadOnlySet<string> references)
    {
        List<int>[] touching = this.neighbours ??= this.Touches();
        var reached = new HashSet<int>();
        var queue = new Queue<int>();

        for (int i = 0; i < this.Nodes.Count; i++)
        {
            if (this.Nodes[i].Kind == NodeKind.Pad && (references.Count == 0 || references.Contains(this.ReferenceOf(this.Nodes[i]))) && reached.Add(i))
                queue.Enqueue(i);
        }

        while (queue.TryDequeue(out int current))
        {
            foreach (int next in touching[current])
            {
                if (!reached.Add(next))
                    continue;

                bool foreignPad = this.Nodes[next].Kind == NodeKind.Pad && references.Count > 0 && !references.Contains(this.ReferenceOf(this.Nodes[next]));

                if (!foreignPad)
                    queue.Enqueue(next);
            }
        }

        return reached;
    }

    private List<int>[] Touches()
    {
        var touching = new List<int>[this.Nodes.Count];
        for (int i = 0; i < touching.Length; i++)
            touching[i] = [];

        void Join(int a, int b)
        {
            touching[a].Add(b);
            touching[b].Add(a);
        }

        List<int> Of(NodeKind kind) => Enumerable.Range(0, this.Nodes.Count).Where(i => this.Nodes[i].Kind == kind).ToList();

        List<int> pads = Of(NodeKind.Pad);
        List<int> segments = Of(NodeKind.Segment);
        List<int> vias = Of(NodeKind.Via);
        List<int> arcs = Of(NodeKind.Arc);
        List<int> zones = Of(NodeKind.Zone);

        for (int i = 0; i < segments.Count; i++)
        {
            (Point a1, Point a2, double aw) = this.SegmentOf(segments[i]);

            for (int j = i + 1; j < segments.Count; j++)
            {
                (Point b1, Point b2, double bw) = this.SegmentOf(segments[j]);

                double distance = Math.Min(
                    Math.Min(WorldGeometry.DistanceToSegment(a1, b1, b2), WorldGeometry.DistanceToSegment(a2, b1, b2)),
                    Math.Min(WorldGeometry.DistanceToSegment(b1, a1, a2), WorldGeometry.DistanceToSegment(b2, a1, a2)));

                if (distance <= (aw / 2) + (bw / 2) + NetGraph.Slack)
                    Join(segments[i], segments[j]);
            }
        }

        foreach (int pad in pads)
        {
            (Point center, double radius) = this.PadCircleOf(pad);

            foreach (int segment in segments)
            {
                (Point s1, Point s2, double width) = this.SegmentOf(segment);

                if (WorldGeometry.DistanceToSegment(center, s1, s2) <= radius + (width / 2) + NetGraph.Slack)
                    Join(pad, segment);
            }

            foreach (int via in vias)
            {
                (Point at, double diameter) = this.ViaOf(via);

                if (WorldGeometry.Distance(center, at) <= radius + (diameter / 2) + NetGraph.Slack)
                    Join(pad, via);
            }
        }

        foreach (int via in vias)
        {
            (Point at, double diameter) = this.ViaOf(via);

            foreach (int segment in segments)
            {
                (Point s1, Point s2, double width) = this.SegmentOf(segment);

                if (WorldGeometry.DistanceToSegment(at, s1, s2) <= (diameter / 2) + (width / 2) + NetGraph.Slack)
                    Join(via, segment);
            }
        }

        foreach (int arc in arcs)
        {
            (Point start, Point mid, Point end, double width) = this.ArcOf(arc);

            foreach (int segment in segments)
            {
                (Point s1, Point s2, double segmentWidth) = this.SegmentOf(segment);

                double distance = Math.Min(
                    WorldGeometry.DistanceToSegment(start, s1, s2),
                    Math.Min(WorldGeometry.DistanceToSegment(mid, s1, s2), WorldGeometry.DistanceToSegment(end, s1, s2)));

                if (distance <= (width / 2) + (segmentWidth / 2) + NetGraph.Slack)
                    Join(arc, segment);
            }

            foreach (int pad in pads)
            {
                (Point center, double radius) = this.PadCircleOf(pad);

                if (NetGraph.NearestOf(center, start, mid, end) <= radius + (width / 2) + NetGraph.Slack)
                    Join(pad, arc);
            }

            foreach (int via in vias)
            {
                (Point at, double diameter) = this.ViaOf(via);

                if (NetGraph.NearestOf(at, start, mid, end) <= (diameter / 2) + (width / 2) + NetGraph.Slack)
                    Join(via, arc);
            }
        }

        // A zone touches what lies inside it or within reach of its edge - asked only of what
        // lies within the zone's bounds.
        var shapes = zones.ToDictionary(z => z, z => new ZoneShape(this.ZoneOf(z)));

        void JoinZones(int node, Rect bounds, Func<ZoneShape, bool> touches)
        {
            foreach (int zone in zones)
            {
                if (NetGraph.Overlap(bounds, shapes[zone].Bounds) && touches(shapes[zone]))
                    Join(zone, node);
            }
        }

        foreach (int pad in pads)
        {
            (Point center, double radius) = this.PadCircleOf(pad);
            double reach = radius + NetGraph.Slack;
            JoinZones(pad, NetGraph.Around(center, center, reach), shape => shape.IsInOrNear(center, reach));
        }

        foreach (int via in vias)
        {
            (Point at, double diameter) = this.ViaOf(via);
            double reach = (diameter / 2) + NetGraph.Slack;
            JoinZones(via, NetGraph.Around(at, at, reach), shape => shape.IsInOrNear(at, reach));
        }

        foreach (int segment in segments)
        {
            (Point s1, Point s2, double width) = this.SegmentOf(segment);
            double reach = (width / 2) + NetGraph.Slack;
            JoinZones(segment, NetGraph.Around(s1, s2, reach), shape => shape.Touches(s1, s2, reach));
        }

        foreach (int arc in arcs)
        {
            (Point start, Point mid, Point end, double width) = this.ArcOf(arc);
            double reach = (width / 2) + NetGraph.Slack;
            Rect bounds = NetGraph.Around(start, end, reach).Union(NetGraph.Around(mid, mid, reach));
            JoinZones(arc, bounds, shape => shape.Touches(start, mid, end, reach));
        }

        return touching;
    }

    // ---- Each piece as the desktop measures it: a pad as a circle as wide as its longer side,
    // tracks 0.25 mm and vias 0.8 mm when the file gives no size. ----

    public (Point Start, Point End, double Width) SegmentOf(int node)
    {
        KiCadSegment segment = this.pcb.Segments[this.Nodes[node].Index];
        return (segment.Start!.Value, segment.End!.Value, segment.Width ?? 0.25);
    }

    public (Point At, double Diameter) ViaOf(int node)
    {
        KiCadVia via = this.pcb.Vias[this.Nodes[node].Index];
        return (via.At!.Value, via.Size ?? 0.8);
    }

    public (Point Start, Point Mid, Point End, double Width) ArcOf(int node)
    {
        KiCadArc arc = this.pcb.Arcs[this.Nodes[node].Index];
        return (arc.Start!.Value, arc.Mid!.Value, arc.End!.Value, arc.Width ?? 0.25);
    }

    public IReadOnlyList<IReadOnlyList<Point>> ZoneOf(int node) => this.pcb.Zones[this.Nodes[node].Index].Polygons;

    private (Point Center, double Radius) PadCircleOf(int node)
    {
        KiCadPad pad = this.PadOf(this.Nodes[node]);
        return (pad.Center!.Value, Math.Max(pad.Size?.X ?? 1.2, pad.Size?.Y ?? 1.2) / 2.0);
    }

    private static double NearestOf(Point point, Point a, Point b, Point c) =>
        Math.Min(WorldGeometry.Distance(point, a), Math.Min(WorldGeometry.Distance(point, b), WorldGeometry.Distance(point, c)));

    // The box round a line from a to b, `reach` out (at least 0.05).
    private static Rect Around(Point a, Point b, double reach)
    {
        double r = Math.Max(0.05, reach);
        double minX = Math.Min(a.X, b.X) - r;
        double minY = Math.Min(a.Y, b.Y) - r;

        return new Rect(minX, minY, Math.Max(0.0001, Math.Max(a.X, b.X) + r - minX), Math.Max(0.0001, Math.Max(a.Y, b.Y) + r - minY));
    }

    // Edges touching count - the desktop's RectsIntersect.
    private static bool Overlap(Rect a, Rect b) => a.Left <= b.Right && a.Right >= b.Left && a.Top <= b.Bottom && a.Bottom >= b.Top;
}
