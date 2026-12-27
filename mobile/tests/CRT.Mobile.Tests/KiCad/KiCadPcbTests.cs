using Avalonia;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// A board file read piece by piece beyond the fixture's: every way a net is named, left out or
// named only once, vias, arcs and pours field by field, and a footprint turned with a pad off
// its centre.
public sealed class KiCadPcbTests
{
    // Nets 0 ("no net"), 1 and 7 are declared; 4 is named only by a pad, 9 by a track and then
    // a pour, 10, 11 and 12 only by a track, via and arc, 13 only by a pour.
    private const string Board = """
        (kicad_pcb (version 20211014) (generator pcbnew)
          (net 0 "")
          (net 1 "GND")
          (net 7 "AAA")
          (footprint "Q" (layer "F.Cu") (at 20 20 90)
            (property "Reference" "Q1")
            (pad "1" smd rect (at 1 0) (size 0.5 0.7) (layers "F.Cu" "F.Mask") (net 1))
            (pad "2" smd rect (at 0 0) (layers "F.Cu") (net 1 "GROUND"))
            (pad "3" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net 0))
            (pad "4" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net 0 ""))
            (pad "5" smd rect (at 0 0) (size 1 1) (layers "F.Cu"))
            (pad "6" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net 4 "PADONLY")))
          (footprint "NoReference" (layer "F.Cu") (at 0 0)
            (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu")))
          (segment (start 0 0) (end 1 0) (width 0.2) (layer "F.Cu") (net 0))
          (segment (start 0 0) (end 1 0) (width 0.2) (layer "F.Cu"))
          (segment (start 0 0) (end 1 0) (width 0.2) (layer "F.Cu") (net 10))
          (segment (start 0 0) (end 1 0) (width 0.2) (layer "F.Cu") (net 9))
          (via (at 3 4) (size 0.6) (drill 0.3) (layers "F.Cu" "In1.Cu") (net 11))
          (arc (start 1 1) (mid 2 2) (end 3 1) (width 0.3) (layer "B.Cu") (net 12))
          (zone (net 9) (net_name "NINE") (layers "F.Cu" "" "B.Cu" "f.cu")
            (polygon (pts (xy 0 0) (xy 4 0) (xy 4 4) (xy 0 4)))
            (filled_polygon (layer "F.Cu") (pts (xy 1 1) (xy 3 1) (xy 2 3))))
          (zone (net 7) (net_name "BBB") (layer "B.Cu")
            (polygon (pts (xy 0 0) (xy 4 0) (xy 4 4))))
          (zone (net 1) (net_name "GND") (layer "F.Cu")
            (polygon (pts (xy 0 0) (xy 4 0))))
          (zone (net 13) (net_name "ZONEONLY") (layer "F.Cu")
            (filled_polygon (layer "F.Cu") (pts (xy 5 5) (xy 6 5) (xy 6 6))))
        )
        """;

    // A pad's own name wins over the declaration's; without one, the declared name; net 0 is
    // "no net" whether the pad leaves its name out or gives it blank.
    [Fact]
    public void A_pad_reads_its_turned_place_size_layers_and_net_its_own_name_first()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb(KiCadPcbTests.Board);
        IReadOnlyList<KiCadPad> pads = pcb.Footprints[0].Pads;

        Assert.Equal(new Point(20, 19), new Point(Math.Round(pads[0].Center!.Value.X, 9), Math.Round(pads[0].Center!.Value.Y, 9)));
        Assert.Equal(new PadSize(0.5, 0.7), pads[0].Size);
        Assert.Equal(["F.Cu", "F.Mask"], pads[0].Layers);
        Assert.Null(pads[1].Size);

        Assert.Equal(
            [("1", "GND", false), ("1", "GROUND", false), ("0", "0", true), ("0", "0", true), (null, null, false), ("4", "PADONLY", false)],
            pads.Select(pad => (pad.Net?.Id, pad.Net?.Name, pad.Net?.IsNoNet ?? false)));

        Assert.Equal(["Q1", ""], pcb.Footprints.Select(f => f.Reference));
    }

    // Each net once, by id: a declaration's name kept, one named only by its number named by it
    // until a pour names it. Net 0 stays "no net" with tracks on it.
    [Fact]
    public void Every_net_named_anywhere_is_read_once_its_declared_name_first()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb(KiCadPcbTests.Board);

        Assert.Equal(
            [
                ("0", "0", true), ("1", "GND", false), ("10", "10", false), ("11", "11", false), ("12", "12", false),
                ("13", "ZONEONLY", false), ("4", "PADONLY", false), ("7", "AAA", false), ("9", "NINE", false),
            ],
            pcb.Nets.Select(net => (net.Id, net.Name, net.IsNoNet)));

        Assert.Equal(["0", null, "10", "9"], pcb.Segments.Select(segment => segment.Net?.Id));
        Assert.Equal("NINE", pcb.Segments[3].Net!.Name);
        Assert.Equal(["0", "1", "10", "11", "12", "13", "4", "7", "9"], pcb.ByNetId.Keys.Order(StringComparer.Ordinal));
    }

    // A pour needs a polygon of three points or more, of either kind; its filled copper is what
    // it is, its outline only when never filled. Its own net name wins.
    [Fact]
    public void Vias_arcs_and_pours_read_whole_and_each_is_found_by_its_net()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb(KiCadPcbTests.Board);

        KiCadVia via = Assert.Single(pcb.Vias);
        Assert.Equal(new KiCadVia(new Point(3, 4), 0.6, via.Layers, via.Net), via);
        Assert.Equal(["F.Cu", "In1.Cu"], via.Layers);
        Assert.Equal("11", via.Net!.Id);

        KiCadArc arc = Assert.Single(pcb.Arcs);
        Assert.Equal(new KiCadArc(new Point(1, 1), new Point(2, 2), new Point(3, 1), 0.3, "B.Cu", arc.Net), arc);
        Assert.Equal("12", arc.Net!.Id);
        Assert.Equal([0], pcb.ByNetId["12"].Arcs);

        Assert.Equal(3, pcb.Zones.Count);
        (KiCadZone nine, KiCadZone seven, KiCadZone thirteen) = (pcb.Zones[0], pcb.Zones[1], pcb.Zones[2]);

        Assert.Equal(["F.Cu", "B.Cu"], nine.Layers);
        Assert.Equal([new Point(0, 0), new Point(4, 0), new Point(4, 4), new Point(0, 4)], Assert.Single(nine.Outlines));
        Assert.Equal([new Point(1, 1), new Point(3, 1), new Point(2, 3)], Assert.Single(nine.Polygons));
        Assert.Equal([0], pcb.ByNetId["9"].Zones);

        Assert.Equal(["B.Cu"], seven.Layers);
        Assert.Empty(seven.Filled);
        Assert.Equal([new Point(0, 0), new Point(4, 0), new Point(4, 4)], Assert.Single(seven.Polygons));
        Assert.Equal(("7", "BBB"), (seven.Net!.Id, seven.Net.Name));

        Assert.Empty(thirteen.Outlines);
        Assert.Equal([new Point(5, 5), new Point(6, 5), new Point(6, 6)], Assert.Single(thirteen.Polygons));
    }

    // A net named by its number on two tracks is an ordinary net, not "no net". A pad on a blank
    // number is on no net, unless it names one. A pour named without a number keeps its name; a
    // track or a pour with neither is on no net.
    [Fact]
    public void A_net_without_a_number_or_named_twice_by_its_number_alone_is_read_as_given()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb("""
            (kicad_pcb (version 20211014) (generator pcbnew)
              (footprint "P" (layer "F.Cu") (at 0 0)
                (property "Reference" "P1")
                (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net ""))
                (pad "2" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net "" "FOO")))
              (segment (start 0 0) (end 1 0) (width 0.2) (layer "F.Cu") (net 10))
              (segment (start 1 0) (end 2 0) (width 0.2) (layer "F.Cu") (net 10))
              (segment (start 2 0) (end 3 0) (width 0.2) (layer "F.Cu"))
              (zone (net_name "LONELY") (layer "F.Cu") (polygon (pts (xy 0 0) (xy 4 0) (xy 4 4))))
              (zone (net_name "") (layer "F.Cu") (polygon (pts (xy 0 0) (xy 4 0) (xy 4 4))))
            )
            """);

        Assert.Equal(("10", "10", false), (Assert.Single(pcb.Nets).Id, pcb.Nets[0].Name, pcb.Nets[0].IsNoNet));

        Assert.Null(pcb.Footprints[0].Pads[0].Net);
        Assert.Equal(("", "FOO"), (pcb.Footprints[0].Pads[1].Net?.Id, pcb.Footprints[0].Pads[1].Net?.Name));

        Assert.Null(pcb.Segments[2].Net);
        Assert.Equal((null, "LONELY"), (pcb.Zones[0].Net?.Id, pcb.Zones[0].Net?.Name));
        Assert.Null(pcb.Zones[1].Net);
    }

    [Fact]
    public void A_board_with_nothing_on_it_has_no_bounds() =>
        Assert.Equal(default, KiCadFixtures.ReadPcb("(kicad_pcb (version 20211014))").WorldBounds);
}
