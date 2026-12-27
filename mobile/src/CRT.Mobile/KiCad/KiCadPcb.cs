using Avalonia;

namespace CRT.Mobile.KiCad;

// A net as an element names it: KiCad's id ("3" in older files, the name itself in KiCad 10),
// its name, and its last part (NetNames.Normalize) - what nets are matched by everywhere.
// IsNoNet: KiCad's "no net", (net 0 "").
internal sealed record KiCadNet(string? Id, string Name, string NormalizedName, bool IsNoNet = false);

internal readonly record struct PadSize(double X, double Y);

internal sealed class KiCadPad
{
    public string? Number { get; init; }
    // "rect", "roundrect", "circle", "oval", ...
    public string? Shape { get; init; }
    public Point? Center { get; init; }
    public PadSize? Size { get; init; }
    // As KiCad writes it - absolute, the footprint's turn already in it.
    public double Rotation { get; init; }
    public IReadOnlyList<string> Layers { get; init; } = [];
    public KiCadNet? Net { get; init; }
}

internal sealed class KiCadFootprint
{
    public string Reference { get; init; } = string.Empty;
    public IReadOnlyList<KiCadPad> Pads { get; init; } = [];
}

internal sealed record KiCadSegment(Point? Start, Point? End, double? Width, string? Layer, KiCadNet? Net);

internal sealed record KiCadVia(Point? At, double? Size, IReadOnlyList<string> Layers, KiCadNet? Net);

internal sealed record KiCadArc(Point? Start, Point? Mid, Point? End, double? Width, string? Layer, KiCadNet? Net);

internal sealed record KiCadZone(IReadOnlyList<string> Layers, KiCadNet? Net, IReadOnlyList<IReadOnlyList<Point>> Outlines, IReadOnlyList<IReadOnlyList<Point>> Filled)
{
    // The copper as poured; the outline only for a zone never filled.
    public IReadOnlyList<IReadOnlyList<Point>> Polygons => this.Filled.Count > 0 ? this.Filled : this.Outlines;
}

// What one net has on the board, by index into the PCB's lists.
internal sealed class NetElements
{
    public List<int> Segments { get; } = [];
    public List<int> Vias { get; } = [];
    public List<int> Arcs { get; } = [];
    public List<int> Zones { get; } = [];
    public List<(int Footprint, int Pad)> Pads { get; } = [];
}

// ###########################################################################################
// ONE .kicad_pcb, AS THE DESKTOP CRT READS IT - its CRT.Data/KiCadRawProjectLoader.ParsePcb and
// the Extract* methods under it, rule for rule:
//
//   - footprints are "footprint" (KiCad 6+) or "module" (KiCad 5) lists, with their reference
//     from fp_text or a "Reference" property;
//   - a pad's (at x y angle) is footprint-local and unturned for x and y but absolute for the
//     angle, so the position is turned by the footprint's angle and the angle is not; a back-side
//     footprint needs no mirroring, KiCad wrote the flip into it;
//   - a net is (net id "name") in older files and (net "name") in KiCad 10, where the id is the
//     name; tracks, vias and zones name it by id alone.
//
// World bounds is everything drawn - tracks, vias, arcs, pads, zones - as one rectangle, as the
// desktop's KiCadFootprintMarks.PcbWorldBounds: every calibration a board saved maps THIS
// rectangle onto its picture, so it must come out exactly the same.
// ###########################################################################################
internal sealed class KiCadPcb
{
    public string FileName { get; init; } = string.Empty;
    public IReadOnlyList<KiCadNet> Nets { get; init; } = [];
    public IReadOnlyList<KiCadFootprint> Footprints { get; init; } = [];
    public IReadOnlyList<KiCadSegment> Segments { get; init; } = [];
    public IReadOnlyList<KiCadVia> Vias { get; init; } = [];
    public IReadOnlyList<KiCadArc> Arcs { get; init; } = [];
    public IReadOnlyList<KiCadZone> Zones { get; init; } = [];

    // Each net id's elements - the desktop's HighlightIndex.
    public IReadOnlyDictionary<string, NetElements> ByNetId { get; init; } = new Dictionary<string, NetElements>();

    public Rect WorldBounds { get; init; }

    public static KiCadPcb Read(SNode root, string fileName)
    {
        List<KiCadNet> nets = KiCadPcb.ReadNets(root);

        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (KiCadNet net in nets)
        {
            if (!string.IsNullOrWhiteSpace(net.Id))
                names[net.Id] = net.Name;
        }

        var noNetIds = new HashSet<string>(nets.Where(n => n.IsNoNet && !string.IsNullOrWhiteSpace(n.Id)).Select(n => n.Id!), StringComparer.OrdinalIgnoreCase);

        List<KiCadFootprint> footprints = KiCadPcb.ReadFootprints(root, names, noNetIds);

        var segments = root.Children("segment")
            .Select(node => new KiCadSegment(
                SNodes.PointOf(node.Child("start")),
                SNodes.PointOf(node.Child("end")),
                SNodes.ToDouble(node.ChildValue("width")),
                node.ChildValue("layer"),
                KiCadPcb.NetOf(node.ChildValue("net"), null, names)))
            .ToList();

        var vias = root.Children("via")
            .Select(node => new KiCadVia(
                SNodes.AtOf(node.Child("at"))?.At,
                SNodes.ToDouble(node.ChildValue("size")),
                node.Child("layers").Args().ToList(),
                KiCadPcb.NetOf(node.ChildValue("net"), null, names)))
            .ToList();

        var arcs = root.Children("arc")
            .Select(node => new KiCadArc(
                SNodes.PointOf(node.Child("start")),
                SNodes.PointOf(node.Child("mid")),
                SNodes.PointOf(node.Child("end")),
                SNodes.ToDouble(node.ChildValue("width")),
                node.ChildValue("layer"),
                KiCadPcb.NetOf(node.ChildValue("net"), null, names)))
            .ToList();

        var zones = new List<KiCadZone>();

        foreach (SNode node in root.Children("zone"))
        {
            List<IReadOnlyList<Point>> outlines = KiCadPcb.PolygonsOf(node, "polygon");
            List<IReadOnlyList<Point>> filled = KiCadPcb.PolygonsOf(node, "filled_polygon");

            if (outlines.Count == 0 && filled.Count == 0)
                continue;

            zones.Add(new KiCadZone(KiCadPcb.ZoneLayersOf(node), KiCadPcb.NetOf(node.ChildValue("net"), node.ChildValue("net_name"), names), outlines, filled));
        }

        var pcb = new KiCadPcb
        {
            FileName = fileName,
            Nets = nets,
            Footprints = footprints,
            Segments = segments,
            Vias = vias,
            Arcs = arcs,
            Zones = zones,
        };

        return new KiCadPcb
        {
            FileName = fileName,
            Nets = nets,
            Footprints = footprints,
            Segments = segments,
            Vias = vias,
            Arcs = arcs,
            Zones = zones,
            ByNetId = KiCadPcb.IndexByNet(pcb),
            WorldBounds = KiCadPcb.BoundsOf(pcb),
        };
    }

    // Every net the file declares or names, by id: a declaration's name wins over a later
    // mention by id alone (the desktop's ExtractPcbNets).
    private static List<KiCadNet> ReadNets(SNode root)
    {
        var byId = new Dictionary<string, KiCadNet>(StringComparer.OrdinalIgnoreCase);

        void Add(string? rawId, string? rawName = null)
        {
            string id = rawId?.Trim() ?? string.Empty;

            if (string.IsNullOrWhiteSpace(id))
                return;

            string name = string.IsNullOrWhiteSpace(rawName) ? id : rawName.Trim();

            // (net 0 "") - a name given, and blank. A KiCad 9 net named "0" is (net "0").
            bool declaredNoNet = id == "0" && rawName is not null && rawName.Trim().Length == 0;

            if (!byId.TryGetValue(id, out KiCadNet? existing))
            {
                byId[id] = new KiCadNet(id, name, NetNames.Normalize(name), declaredNoNet);
                return;
            }

            if (string.IsNullOrWhiteSpace(existing.Name) || string.Equals(existing.Name, id, StringComparison.OrdinalIgnoreCase))
                byId[id] = new KiCadNet(existing.Id, name, NetNames.Normalize(name), string.IsNullOrWhiteSpace(rawName) && (existing.IsNoNet || declaredNoNet));
        }

        foreach (SNode net in root.Children("net"))
            Add(net.Arg(0), net.Arg(1));

        foreach (SNode footprint in KiCadPcb.FootprintNodes(root))
        {
            foreach (SNode pad in footprint.Children("pad"))
            {
                if (pad.Child("net") is { } net)
                    Add(net.Arg(0), net.Arg(1));
            }
        }

        foreach (string kind in (string[])["segment", "via", "arc"])
        {
            foreach (SNode node in root.Children(kind))
                Add(node.ChildValue("net"));
        }

        foreach (SNode zone in root.Children("zone"))
            Add(zone.ChildValue("net"), zone.ChildValue("net_name"));

        return byId.Values.OrderBy(net => net.Id, StringComparer.OrdinalIgnoreCase).ToList();
    }

    private static IEnumerable<SNode> FootprintNodes(SNode root) => root.Children("footprint").Concat(root.Children("module"));

    private static List<KiCadFootprint> ReadFootprints(SNode root, Dictionary<string, string> names, HashSet<string> noNetIds)
    {
        var footprints = new List<KiCadFootprint>();

        foreach (SNode node in KiCadPcb.FootprintNodes(root))
        {
            (Point At, double Angle)? footprintAt = SNodes.AtOf(node.Child("at"));
            double footprintAngle = footprintAt?.Angle ?? 0.0;
            var pads = new List<KiCadPad>();

            foreach (SNode padNode in node.Children("pad"))
            {
                (Point At, double Angle) padAt = SNodes.AtOf(padNode.Child("at")) ?? (default, 0.0);
                Point turned = KiCadPcb.Rotate(padAt.At, footprintAngle);

                SNode? netNode = padNode.Child("net");
                string? netId = netNode.Arg(0);
                string? inlineName = netNode.Arg(1);
                string? netName = !string.IsNullOrWhiteSpace(inlineName)
                    ? inlineName
                    : !string.IsNullOrWhiteSpace(netId) && names.TryGetValue(netId, out string? mapped) ? mapped : netId;

                SNode? sizeNode = padNode.Child("size");

                pads.Add(new KiCadPad
                {
                    Number = padNode.Arg(0),
                    Shape = padNode.Arg(2),
                    Center = footprintAt is { } at ? new Point(at.At.X + turned.X, at.At.Y + turned.Y) : null,
                    Size = sizeNode is null ? null : new PadSize(SNodes.ToDouble(sizeNode.Arg(0)) ?? 0.0, SNodes.ToDouble(sizeNode.Arg(1)) ?? 0.0),
                    Rotation = padAt.Angle,
                    Layers = padNode.Child("layers").Args().ToList(),
                    Net = string.IsNullOrWhiteSpace(netId) && string.IsNullOrWhiteSpace(netName)
                        ? null
                        : new KiCadNet(
                            netId,
                            netName ?? string.Empty,
                            NetNames.Normalize(netName),
                            !string.IsNullOrWhiteSpace(netId) && noNetIds.Contains(netId) && string.IsNullOrWhiteSpace(inlineName)),
                });
            }

            footprints.Add(new KiCadFootprint { Reference = KiCadPcb.TextOf(node, "reference") ?? string.Empty, Pads = pads });
        }

        return footprints;
    }

    // fp_text reference/value, or a "Reference"/"Value" property.
    private static string? TextOf(SNode footprint, string kind)
    {
        foreach (SNode text in footprint.Children("fp_text"))
        {
            if (string.Equals(text.Arg(0), kind, StringComparison.OrdinalIgnoreCase))
                return text.Arg(1);
        }

        foreach (SNode property in footprint.Children("property"))
        {
            if (string.Equals(property.Arg(0), kind, StringComparison.OrdinalIgnoreCase))
                return property.Arg(1);
        }

        return null;
    }

    // A track's, via's or zone's net, by id - or by the name a zone gives too.
    private static KiCadNet? NetOf(string? netId, string? givenName, Dictionary<string, string> names)
    {
        if (string.IsNullOrWhiteSpace(netId) && string.IsNullOrWhiteSpace(givenName))
            return null;

        string? id = string.IsNullOrWhiteSpace(netId) ? null : netId.Trim();
        string name = !string.IsNullOrWhiteSpace(givenName)
            ? givenName.Trim()
            : id is not null && names.TryGetValue(id, out string? mapped) && !string.IsNullOrWhiteSpace(mapped) ? mapped : id ?? string.Empty;

        return new KiCadNet(id, name, NetNames.Normalize(name));
    }

    private static List<string> ZoneLayersOf(SNode zone)
    {
        var layers = zone.Child("layers").Args()
            .Where(layer => !string.IsNullOrWhiteSpace(layer))
            .Select(layer => layer.Trim())
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (layers.Count == 0 && zone.ChildValue("layer")?.Trim() is { Length: > 0 } single)
            layers.Add(single);

        return layers;
    }

    private static List<IReadOnlyList<Point>> PolygonsOf(SNode zone, string kind) =>
        zone.Children(kind)
            .Select(polygon => (IReadOnlyList<Point>)SNodes.PointsOf(polygon))
            .Where(points => points.Count >= 3)
            .ToList();

    // KiCad's angles turn against the Y-down axis (the desktop's RotatePoint).
    private static Point Rotate(Point point, double degrees)
    {
        double radians = Math.PI * -degrees / 180.0;
        double cos = Math.Cos(radians);
        double sin = Math.Sin(radians);

        return new Point((point.X * cos) - (point.Y * sin), (point.X * sin) + (point.Y * cos));
    }

    private static Dictionary<string, NetElements> IndexByNet(KiCadPcb pcb)
    {
        var index = new Dictionary<string, NetElements>(StringComparer.OrdinalIgnoreCase);

        NetElements? Of(KiCadNet? net)
        {
            string key = net?.Id?.Trim() ?? string.Empty;

            if (key.Length == 0)
                return null;

            if (!index.TryGetValue(key, out NetElements? elements))
                index[key] = elements = new NetElements();

            return elements;
        }

        for (int i = 0; i < pcb.Segments.Count; i++)
            Of(pcb.Segments[i].Net)?.Segments.Add(i);

        for (int i = 0; i < pcb.Vias.Count; i++)
            Of(pcb.Vias[i].Net)?.Vias.Add(i);

        for (int i = 0; i < pcb.Arcs.Count; i++)
            Of(pcb.Arcs[i].Net)?.Arcs.Add(i);

        for (int i = 0; i < pcb.Zones.Count; i++)
            Of(pcb.Zones[i].Net)?.Zones.Add(i);

        for (int f = 0; f < pcb.Footprints.Count; f++)
        {
            for (int p = 0; p < pcb.Footprints[f].Pads.Count; p++)
                Of(pcb.Footprints[f].Pads[p].Net)?.Pads.Add((f, p));
        }

        return index;
    }

    private static Rect BoundsOf(KiCadPcb pcb)
    {
        var bounds = new WorldBox();

        foreach (KiCadSegment segment in pcb.Segments)
        {
            bounds.Include(segment.Start);
            bounds.Include(segment.End);
        }

        foreach (KiCadVia via in pcb.Vias)
            bounds.Include(via.At);

        foreach (KiCadArc arc in pcb.Arcs)
        {
            bounds.Include(arc.Start);
            bounds.Include(arc.Mid);
            bounds.Include(arc.End);
        }

        foreach (KiCadPad pad in pcb.Footprints.SelectMany(f => f.Pads))
        {
            if (pad.Center is not { } center)
                continue;

            double halfWidth = (pad.Size?.X ?? 0.0) / 2.0;
            double halfHeight = (pad.Size?.Y ?? 0.0) / 2.0;

            bounds.Include(new Point(center.X - halfWidth, center.Y - halfHeight));
            bounds.Include(new Point(center.X + halfWidth, center.Y + halfHeight));
        }

        foreach (KiCadZone zone in pcb.Zones)
        {
            foreach (Point point in zone.Polygons.SelectMany(p => p))
                bounds.Include(point);
        }

        return bounds.Rect;
    }
}

// The smallest rectangle round every point included - at least 0.0001 across, as the desktop's.
internal sealed class WorldBox
{
    private bool any;
    private double minX;
    private double minY;
    private double maxX;
    private double maxY;

    public Rect Rect => this.any
        ? new Rect(this.minX, this.minY, Math.Max(0.0001, this.maxX - this.minX), Math.Max(0.0001, this.maxY - this.minY))
        : default;

    public void Include(Point? point)
    {
        if (point is not { } p)
            return;

        if (!this.any)
        {
            (this.minX, this.maxX, this.minY, this.maxY, this.any) = (p.X, p.X, p.Y, p.Y, true);
            return;
        }

        this.minX = Math.Min(this.minX, p.X);
        this.maxX = Math.Max(this.maxX, p.X);
        this.minY = Math.Min(this.minY, p.Y);
        this.maxY = Math.Max(this.maxY, p.Y);
    }
}
