using Avalonia;
using CRT.Mobile.KiCad;

namespace CRT.Mobile.Tests.KiCad;

// Which copper of a net touches which, and how far a component's traces run - each joining rule
// right at its edge: two pieces touch when they come within their half widths and 0.05 mm, so
// at that distance they join and 0.01 mm further they do not. The boards are made here, piece
// by piece, every piece on the one net; a trace is followed from a pad, as a tap on a component
// does.
public sealed class NetGraphTests
{
    private const double Slack = 0.05;

    // ---- What a side's pieces are ----

    [Fact]
    public void Only_the_pieces_whose_place_is_given_and_that_show_on_the_side_are_its_pieces()
    {
        NetGraph graph = NetGraphTests.Graph(
            parts:
            [
                NetGraphTests.Part("A", 0, 0),
                new KiCadFootprint { Reference = "B", Pads = [new KiCadPad { Number = "1", Center = null, Layers = ["F.Cu"] }] },
                NetGraphTests.Part("C", 5, 5, layers: ["B.Cu"]),
                NetGraphTests.Part("D", 9, 9, layers: ["*.Cu"]),
            ],
            tracks:
            [
                NetGraphTests.Track(0, 0, 1, 0),
                new KiCadSegment(null, new Point(1, 1), 0.25, "F.Cu", null),
                new KiCadSegment(new Point(1, 1), null, 0.25, "F.Cu", null),
                NetGraphTests.Track(0, 0, 1, 0, layer: "B.Cu"),
                NetGraphTests.Track(0, 0, 1, 0, layer: " f.cu "),
            ],
            vias:
            [
                NetGraphTests.Via(0, 0),
                new KiCadVia(null, 0.8, ["F.Cu", "B.Cu"], null),
                NetGraphTests.Via(0, 0, layers: ["B.Cu", "In1.Cu"]),
            ],
            arcs:
            [
                NetGraphTests.Arc((0, 0), (1, 1), (2, 0)),
                new KiCadArc(null, new Point(1, 1), new Point(2, 0), 0.25, "F.Cu", null),
                new KiCadArc(new Point(0, 0), null, new Point(2, 0), 0.25, "F.Cu", null),
                new KiCadArc(new Point(0, 0), new Point(1, 1), null, 0.25, "F.Cu", null),
                NetGraphTests.Arc((0, 0), (1, 1), (2, 0), layer: "B.Cu"),
            ],
            pours:
            [
                NetGraphTests.Pour(0, 0, 4, 4),
                NetGraphTests.Pour(0, 0, 4, 4, layers: ["B.Cu"]),
                new KiCadZone(["F.Cu"], null, [], []),
                new KiCadZone(["F.Cu"], null, [[]], []),
            ]);

        Assert.Equal(
            ["Pad A", "Pad D", "Segment 0", "Segment 4", "Via 0", "Arc 0", "Zone 0"],
            graph.Nodes.Select((_, i) => NetGraphTests.NameOf(graph, i)));
    }

    [Theory]
    [InlineData(new string[] { }, true)]
    [InlineData(new[] { "F.Cu" }, true)]
    [InlineData(new[] { " f.cu " }, true)]
    [InlineData(new[] { "*.Cu" }, true)]
    [InlineData(new[] { "B.Cu", "*.cu" }, true)]
    [InlineData(new[] { "B.Cu" }, false)]
    [InlineData(new[] { "F.Mask", "B.Cu" }, false)]
    [InlineData(new[] { "", " " }, false)]
    public void A_pad_via_or_pour_shows_on_its_side_on_every_copper_side_or_when_it_names_none(string[] layers, bool shows) =>
        Assert.Equal(shows, NetGraph.ShowsOn(layers, "F.Cu"));

    // ---- How far a component's traces run ----

    // U1's track runs to R1's pad; R1's other track runs on to C1. The tracks do not touch each
    // other, so the way on is through R1's pad - which ends U1's trace and carries R1's.
    [Fact]
    public void A_trace_runs_to_the_next_components_pad_and_stops_there()
    {
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Part("U1", 0, 0), NetGraphTests.Part("R1", 10, 0, 1.5, 1.5), NetGraphTests.Part("C1", 20, 0)],
            tracks: [NetGraphTests.Track(0, 0, 9.5, 0), NetGraphTests.Track(10.5, 0, 20, 0)]);

        Assert.Equal(["Pad R1", "Pad U1", "Segment 0"], NetGraphTests.Reached(graph, "U1"));
        Assert.Equal(["Pad C1", "Pad R1", "Pad U1", "Segment 0", "Segment 1"], NetGraphTests.Reached(graph, "U1", "R1"));
        Assert.Equal(["Pad C1", "Pad R1", "Segment 1"], NetGraphTests.Reached(graph, "C1"));
        Assert.Equal(["Pad C1", "Pad R1", "Pad U1", "Segment 0", "Segment 1"], NetGraphTests.Reached(graph));
    }

    // ---- Copper to copper, each at the edge of touching ----

    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void Two_tracks_side_by_side_touch_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.2 / 2) + (0.4 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Part("A", 0, 0)],
            tracks: [NetGraphTests.Track(0, 0, 10, 0, 0.2), NetGraphTests.Track(5, edge, 10, edge, 0.4)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Segment 1"));
    }

    // A track ending on the middle of another: the nearest of the four ends to the other track
    // decides, whichever of the two the file lists first.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_track_ending_on_another_tracks_side_touches_it_whichever_comes_first(bool stemFirst)
    {
        KiCadSegment bar = NetGraphTests.Track(0, 0, 10, 0);
        KiCadSegment stem = NetGraphTests.Track(5, 0, 5, 5);
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", 5, 5)], tracks: stemFirst ? [stem, bar] : [bar, stem]);

        Assert.Equal(["Pad A", "Segment 0", "Segment 1"], NetGraphTests.Reached(graph, "A"));
    }

    // A pad is a circle as wide as its longer side, either way round.
    [Theory]
    [InlineData(0.9, 0.5, 0.0, true)]
    [InlineData(0.9, 0.5, 0.01, false)]
    [InlineData(0.5, 0.9, 0.0, true)]
    [InlineData(0.5, 0.9, 0.01, false)]
    public void A_pad_touches_a_track_within_half_its_longer_side_the_tracks_half_width_and_005_mm(double width, double height, double beyond, bool touch)
    {
        double edge = (Math.Max(width, height) / 2.0) + (0.2 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", 0, 0, width, height)], tracks: [NetGraphTests.Track(-1, edge, 1, edge, 0.2)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Segment 0"));
    }

    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void A_pad_touches_a_via_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.9 / 2.0) + (0.6 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", 0, 0, 0.5, 0.9)], vias: [NetGraphTests.Via(edge, 0, 0.6)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Via 0"));
    }

    // The trace starts at a pad no bigger than a pin's tip on the via, too small to reach the
    // track itself.
    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void A_via_touches_a_track_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.6 / 2) + (0.2 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Tip("A", 0, 0)], tracks: [NetGraphTests.Track(-1, edge, 1, edge, 0.2)], vias: [NetGraphTests.Via(0, 0, 0.6)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Segment 0"));
    }

    // Only the arc's end comes near the other piece - its start and middle are far off. The trace
    // starts at a tip on the arc's start.
    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void An_arc_touches_a_track_where_its_end_comes_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.4 / 2) + (0.2 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Tip("A", 0, -4)],
            tracks: [NetGraphTests.Track(-1, edge, 1, edge, 0.2)],
            arcs: [NetGraphTests.Arc((0, -4), (-2, -2), (0, 0), 0.4)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Segment 0"));
    }

    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void A_pad_touches_an_arc_where_its_end_comes_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.9 / 2.0) + (0.4 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", 0, 0)], arcs: [NetGraphTests.Arc((edge, 4), (edge + 2, 2), (edge, 0), 0.4)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Arc 0"));
    }

    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void A_via_touches_an_arc_where_its_end_comes_within_their_half_widths_and_005_mm(double beyond, bool touch)
    {
        double edge = (0.6 / 2) + (0.4 / 2) + NetGraphTests.Slack + beyond;
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Tip("A", 0, 0)],
            vias: [NetGraphTests.Via(0, 0, 0.6)],
            arcs: [NetGraphTests.Arc((edge, 4), (edge + 2, 2), (edge, 0), 0.4)]);

        Assert.Equal(touch, NetGraphTests.Reached(graph, "A").Contains("Arc 0"));
    }

    // A file that gives no size: a pad 1.2 mm, a via 0.8 mm, a track or arc 0.25 mm - the
    // desktop's sizes.
    [Theory]
    [InlineData(0.0, true)]
    [InlineData(0.01, false)]
    public void A_piece_without_its_size_is_the_desktops_size(double beyond, bool touch)
    {
        double padToTrack = (1.2 / 2.0) + (0.25 / 2) + NetGraphTests.Slack + beyond;
        double viaToTrack = (0.8 / 2) + (0.2 / 2) + NetGraphTests.Slack + beyond;
        double arcToTrack = (0.25 / 2) + (0.2 / 2) + NetGraphTests.Slack + beyond;

        NetGraph pad = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", 0, 0, null, null)], tracks: [NetGraphTests.Track(-1, padToTrack, 1, padToTrack, null)]);
        NetGraph via = NetGraphTests.Graph(parts: [NetGraphTests.Tip("A", 0, 0)], tracks: [NetGraphTests.Track(-1, viaToTrack, 1, viaToTrack, 0.2)], vias: [NetGraphTests.Via(0, 0, null)]);
        NetGraph arc = NetGraphTests.Graph(
            parts: [NetGraphTests.Tip("A", 0, -4)],
            tracks: [NetGraphTests.Track(-1, arcToTrack, 1, arcToTrack, 0.2)],
            arcs: [NetGraphTests.Arc((0, -4), (-2, -2), (0, 0), null)]);

        Assert.Equal(touch, NetGraphTests.Reached(pad, "A").Contains("Segment 0"));
        Assert.Equal(touch, NetGraphTests.Reached(via, "A").Contains("Segment 0"));
        Assert.Equal(touch, NetGraphTests.Reached(arc, "A").Contains("Segment 0"));
    }

    // ---- A pour, 10 mm square from (-20, -20) to (-10, -10) ----

    // A 0.9 mm pad reaches 0.45 + 0.05 mm: just at the pour's edge on each side it joins the
    // pour, 0.1 mm further it does not.
    [Theory]
    [InlineData(-20.5, -15, true)]
    [InlineData(-9.5, -15, true)]
    [InlineData(-15, -20.5, true)]
    [InlineData(-15, -9.5, true)]
    [InlineData(-20.6, -15, false)]
    [InlineData(-9.4, -15, false)]
    [InlineData(-15, -20.6, false)]
    [InlineData(-15, -9.4, false)]
    public void A_pad_joins_a_pour_its_copper_reaches_on_any_side(double x, double y, bool joins)
    {
        NetGraph graph = NetGraphTests.Graph(parts: [NetGraphTests.Part("A", x, y)], pours: [NetGraphTests.Pour(-20, -20, -10, -10)]);

        Assert.Equal(joins, NetGraphTests.Reached(graph, "A").Contains("Zone 0"));
    }

    // From a tip in the middle of the pour: a 0.9 mm via, track or arc reaching just to its edge
    // joins it, 0.1 mm further not.
    [Theory]
    [InlineData("Via", 0.0, true)]
    [InlineData("Via", 0.1, false)]
    [InlineData("Track", 0.0, true)]
    [InlineData("Track", 0.1, false)]
    [InlineData("Arc", 0.0, true)]
    [InlineData("Arc", 0.1, false)]
    public void A_via_track_or_arc_joins_a_pour_it_reaches(string kind, double beyond, bool joins)
    {
        double x = -9.5 + beyond;
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Tip("Z", -15, -15)],
            tracks: kind == "Track" ? [NetGraphTests.Track(x, -12, x, -18, 0.9)] : [],
            vias: kind == "Via" ? [NetGraphTests.Via(x, -15, 0.9)] : [],
            arcs: kind == "Arc" ? [NetGraphTests.Arc((x, -16), (x + 0.5, -15), (x, -14), 0.9)] : [],
            pours: [NetGraphTests.Pour(-20, -20, -10, -10)]);

        Assert.Equal(joins, NetGraphTests.Reached(graph, "Z").Contains(kind == "Track" ? "Segment 0" : $"{kind} 0"));
    }

    // Tracks running out of the pour to the right and down, in from the left and from above, and
    // an arc bulging in from the left with both its ends outside - each joins it.
    [Fact]
    public void A_track_or_arc_with_only_part_of_it_on_a_pour_joins_it()
    {
        NetGraph graph = NetGraphTests.Graph(
            parts: [NetGraphTests.Tip("Z", -15, -15)],
            tracks:
            [
                NetGraphTests.Track(-13, -15, -5, -15),
                NetGraphTests.Track(-15, -13, -15, -5),
                NetGraphTests.Track(-25, -15, -17, -15),
                NetGraphTests.Track(-15, -25, -15, -17),
            ],
            arcs: [NetGraphTests.Arc((-21, -13), (-19, -12), (-21, -11))],
            pours: [NetGraphTests.Pour(-20, -20, -10, -10)]);

        Assert.Equal(["Arc 0", "Pad Z", "Segment 0", "Segment 1", "Segment 2", "Segment 3", "Zone 0"], NetGraphTests.Reached(graph, "Z"));
    }

    // ---- The board ----

    // Every piece is on the net.
    private static NetGraph Graph(
        KiCadFootprint[]? parts = null,
        KiCadSegment[]? tracks = null,
        KiCadVia[]? vias = null,
        KiCadArc[]? arcs = null,
        KiCadZone[]? pours = null)
    {
        var pcb = new KiCadPcb { Footprints = parts ?? [], Segments = tracks ?? [], Vias = vias ?? [], Arcs = arcs ?? [], Zones = pours ?? [] };
        var net = new NetElements();

        for (int footprint = 0; footprint < pcb.Footprints.Count; footprint++)
        {
            for (int pad = 0; pad < pcb.Footprints[footprint].Pads.Count; pad++)
                net.Pads.Add((footprint, pad));
        }

        net.Segments.AddRange(Enumerable.Range(0, pcb.Segments.Count));
        net.Vias.AddRange(Enumerable.Range(0, pcb.Vias.Count));
        net.Arcs.AddRange(Enumerable.Range(0, pcb.Arcs.Count));
        net.Zones.AddRange(Enumerable.Range(0, pcb.Zones.Count));

        return new NetGraph(pcb, net, "F.Cu");
    }

    // A component of one pad, `width` x `height` mm.
    private static KiCadFootprint Part(string reference, double x, double y, double? width = 0.9, double? height = 0.9, string[]? layers = null) => new()
    {
        Reference = reference,
        Pads =
        [
            new KiCadPad
            {
                Number = "1",
                Center = new Point(x, y),
                Size = width is null || height is null ? null : new PadSize(width.Value, height.Value),
                Layers = layers ?? ["F.Cu"],
            },
        ],
    };

    // A pad 0.1 mm across: it reaches only what is right at it.
    private static KiCadFootprint Tip(string reference, double x, double y) => NetGraphTests.Part(reference, x, y, 0.1, 0.1);

    private static KiCadSegment Track(double x1, double y1, double x2, double y2, double? width = 0.25, string layer = "F.Cu") =>
        new(new Point(x1, y1), new Point(x2, y2), width, layer, null);

    private static KiCadVia Via(double x, double y, double? size = 0.8, string[]? layers = null) =>
        new(new Point(x, y), size, layers ?? ["F.Cu", "B.Cu"], null);

    private static KiCadArc Arc((double X, double Y) start, (double X, double Y) mid, (double X, double Y) end, double? width = 0.25, string layer = "F.Cu") =>
        new(new Point(start.X, start.Y), new Point(mid.X, mid.Y), new Point(end.X, end.Y), width, layer, null);

    private static KiCadZone Pour(double left, double top, double right, double bottom, string[]? layers = null) =>
        new(layers ?? ["F.Cu"], null, [[new Point(left, top), new Point(right, top), new Point(right, bottom), new Point(left, bottom)]], []);

    // What the trace from these components' pads reaches - from every pad when none is named.
    private static List<string> Reached(NetGraph graph, params string[] references) =>
        graph.Reach(new HashSet<string>(references, StringComparer.OrdinalIgnoreCase))
            .Select(i => NetGraphTests.NameOf(graph, i))
            .Order(StringComparer.Ordinal)
            .ToList();

    private static string NameOf(NetGraph graph, int node) =>
        graph.Nodes[node].Kind == NodeKind.Pad ? $"Pad {graph.ReferenceOf(graph.Nodes[node])}" : $"{graph.Nodes[node].Kind} {graph.Nodes[node].Index}";
}
