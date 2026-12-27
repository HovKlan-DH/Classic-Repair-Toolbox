using Avalonia;
using Avalonia.Media;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// What a picture of the fixture's board draws and what a tap on it picks. A board picture is the
// PCB's world bounds (9.2..50.5 x 9.2..20.5 mm) at 10 pixels a millimetre, so world (x, y) is
// pixel ((x - 9.2) * 10, (y - 9.2) * 10) - mirrored across on the bottom.
public sealed class PictureTracesTests : IDisposable
{
    private static readonly Size Image = new(413, 113);

    private readonly TempFolder folder = new();
    private readonly KiCadProject project;

    public PictureTracesTests() => this.project = KiCadFixtures.LoadProject(this.folder.Path);

    public void Dispose() => this.folder.Dispose();

    private static HashSet<string> Set(params string[] names) => new(names, StringComparer.OrdinalIgnoreCase);

    private PictureTraces Picture(string name, string highlightColor = "")
    {
        var board = new BoardFile();
        var row = new SchematicRow { Name = name, HighlightColor = highlightColor };
        board.Schematics.Add(row);

        if (name == "Bottom (replica)")
            board.KiCadCalibrations.Add(new KiCadCalibrationRow { Schematic = name, MirrorX = true });

        return PictureTraces.For(this.project, board, row, PictureTracesTests.Image)!;
    }

    // ---- What a component's traces reach ----

    // On the top, U1's A0 runs to R1's pad and stops there; C1's piece of A0 is not reached on
    // this side - U1 gets there underneath, through the via.
    [Fact]
    public void A_components_copper_runs_to_the_next_component_on_each_side()
    {
        NetGraph top = this.project.GraphOf(0, "3", "F.Cu");
        NetGraph bottom = this.project.GraphOf(0, "3", "B.Cu");

        Assert.Equal(["Pad R1", "Pad U1", "Segment 0", "Segment 1"], PictureTracesTests.Names(top, top.Reach(PictureTracesTests.Set("U1"))));
        Assert.Equal(["Pad U1", "Segment 3", "Segment 4", "Via 0"], PictureTracesTests.Names(bottom, bottom.Reach(PictureTracesTests.Set("U1"))));
        Assert.Equal(["Pad C1", "Segment 2", "Via 0"], PictureTracesTests.Names(top, top.Reach(PictureTracesTests.Set("C1"))));
    }

    // ---- What a tap picks ----

    [Fact]
    public void A_tap_on_a_track_or_pad_picks_its_net()
    {
        PictureTraces top = this.Picture("Top (replica)");

        Assert.Equal("A0", top.NetAt(top.ToImage(new Point(15, 10.3)), reach: 2));
        Assert.Equal("GND", top.NetAt(top.ToImage(new Point(31, 11)), reach: 2));
        Assert.Equal("~{RESET}", top.NetAt(top.ToImage(new Point(10.5, 12.8)), reach: 2));
        Assert.Null(top.NetAt(top.ToImage(new Point(15, 16)), reach: 2));
    }

    // The bottom picture is mirrored across: the same world point lies elsewhere on it.
    [Fact]
    public void A_tap_on_the_bottom_picks_the_bottoms_copper_where_the_mirrored_picture_shows_it()
    {
        PictureTraces bottom = this.Picture("Bottom (replica)");
        Point onBottomTrack = bottom.ToImage(new Point(30, 20));

        Assert.Equal(413 - ((30 - 9.2) * 10), onBottomTrack.X, precision: 6);
        Assert.Equal("A0", bottom.NetAt(onBottomTrack, reach: 2));
        Assert.Null(bottom.NetAt(bottom.ToImage(new Point(25, 10)), reach: 2));
    }

    // A ground pour lies under most of a board: a tap there is for the picture, not the net.
    [Fact]
    public void A_tap_in_a_pour_picks_nothing()
    {
        PictureTraces bottom = this.Picture("Bottom (replica)");

        Assert.Null(bottom.NetAt(bottom.ToImage(new Point(29, 13.5)), reach: 2));
    }

    [Fact]
    public void A_tap_on_a_sheets_wire_picks_its_net_and_on_a_child_its_own_name()
    {
        PictureTraces main = this.Picture("main");
        PictureTraces child = this.Picture("Child sheet");

        Assert.Equal("A0", main.NetAt(main.ToImage(new Point(20, 15)), reach: 2));
        Assert.Equal("GND", main.NetAt(main.ToImage(new Point(58, 50)), reach: 2), StringComparer.OrdinalIgnoreCase);
        Assert.Null(main.NetAt(main.ToImage(new Point(40, 40)), reach: 2));
        Assert.Equal("CNT1", child.NetAt(child.ToImage(new Point(35, 30)), reach: 2));
    }

    // ---- What is drawn ----

    [Fact]
    public void Nothing_chosen_and_nothing_traced_draws_nothing()
    {
        Assert.True(this.Picture("Top (replica)").Draw(PictureTracesTests.Set(), PictureTracesTests.Set()).IsEmpty);
        Assert.True(this.Picture("main").Draw(PictureTracesTests.Set(), PictureTracesTests.Set()).IsEmpty);
    }

    // The other side underneath in its own colour (DodgerBlue when blank), this side over it in
    // the picture's highlight colour, and the chosen component's first pin orange, framed, last.
    [Fact]
    public void A_chosen_components_traces_are_drawn_the_other_side_first_and_its_first_pin_last()
    {
        PictureTraces top = this.Picture("Top (replica)", highlightColor: "Red");

        TraceDrawing drawing = top.Draw(PictureTracesTests.Set("U1"), PictureTracesTests.Set());
        List<LinesMark> lines = drawing.Marks.OfType<LinesMark>().ToList();
        PadMark last = (PadMark)drawing.Marks[^1];

        Assert.Equal(2, lines.Count);
        Assert.Equal(Colors.DodgerBlue, ((ISolidColorBrush)lines[0].Brush).Color);
        Assert.Equal([top.ToImage(new Point(45, 20)), top.ToImage(new Point(12, 20))], lines[0].Lines[0]);
        Assert.Equal(Colors.Red, ((ISolidColorBrush)lines[1].Brush).Color);
        Assert.Equal(0.45, lines[1].Brush.Opacity, precision: 6);
        Assert.True(last.Framed);
        Assert.Equal(Colors.Orange, ((ISolidColorBrush)last.Brush).Color);
        Assert.Equal(top.ToImage(new Point(10, 10)), last.Center);
        Assert.Single(drawing.Marks.OfType<PadMark>(), pad => pad.Framed);
    }

    // C1's piece of A0 shows only once the net is traced whole.
    [Fact]
    public void A_traced_net_is_drawn_whole()
    {
        PictureTraces top = this.Picture("Top (replica)");
        Point c1 = top.ToImage(new Point(50, 20));

        TraceDrawing chosen = top.Draw(PictureTracesTests.Set("U1"), PictureTracesTests.Set());
        TraceDrawing traced = top.Draw(PictureTracesTests.Set(), PictureTracesTests.Set("A0"));

        Assert.DoesNotContain(chosen.Marks.OfType<PadMark>(), pad => pad.Center == c1);
        Assert.Contains(traced.Marks.OfType<PadMark>(), pad => pad.Center == c1);
        Assert.DoesNotContain(traced.Marks.OfType<PadMark>(), pad => pad.Framed);
    }

    // The bottom's ground pour shows on the top picture too, underneath.
    [Fact]
    public void A_traced_pour_is_drawn_on_the_other_sides_picture_too()
    {
        PictureTraces top = this.Picture("Top (replica)");

        TraceDrawing traced = top.Draw(PictureTracesTests.Set(), PictureTracesTests.Set("GND"));

        AreaMark pour = Assert.IsType<AreaMark>(traced.Marks[0]);
        Assert.Equal(top.ToImage(new Point(28, 11)), pour.Polygons.Single()[0]);
    }

    [Fact]
    public void A_traced_net_on_a_sheet_is_its_wires_and_on_a_child_its_other_name_too()
    {
        TraceDrawing main = this.Picture("main").Draw(PictureTracesTests.Set(), PictureTracesTests.Set("A0"));
        TraceDrawing child = this.Picture("Child sheet").Draw(PictureTracesTests.Set(), PictureTracesTests.Set("CNT"));

        LinesMark mainWires = Assert.IsType<LinesMark>(main.Marks.Single());
        Assert.Equal(2, mainWires.Lines.Count);
        Assert.Equal(Colors.Orange, ((ISolidColorBrush)mainWires.Brush).Color);
        Assert.Single(Assert.IsType<LinesMark>(child.Marks.Single()).Lines);
    }

    [Theory]
    [InlineData("U1", "1", true)]
    [InlineData("U1", "2", false)]
    public void The_first_pin_is_pin_1(string reference, string number, bool first)
    {
        KiCadFootprint footprint = this.project.Pcbs[0].Footprints.Single(f => f.Reference == reference);

        Assert.Equal(first, PictureTraces.IsFirstPin(footprint, footprint.Pads.Single(p => p.Number == number), "F.Cu"));
    }

    // A footprint without pin 1 on the side marks its first pad by number: numbers by value,
    // before names ("+" too), names ignoring case; a pad without a number is no pin. `pads`:
    // "number[:layer]", on the top when no layer is named; "~" a pad with no number at all.
    [Theory]
    [InlineData("0,1,2", "F.Cu", "0", false)]
    [InlineData("10,2,A", "F.Cu", "2", true)]
    [InlineData("10,2,A", "F.Cu", "10", false)]
    [InlineData("B,a,3", "F.Cu", "3", true)]
    [InlineData("B,a", "F.Cu", "a", true)]
    [InlineData("+,2", "F.Cu", "2", true)]
    [InlineData("2,+", "F.Cu", "2", true)]
    [InlineData(",A", "F.Cu", "A", true)]
    [InlineData(",A", "F.Cu", "", false)]
    [InlineData("~,Z", "F.Cu", "Z", true)]
    [InlineData("1:B.Cu,2,3", "F.Cu", "2", true)]
    [InlineData("2,3:B.Cu", "B.Cu", "3", true)]
    [InlineData("2", "B.Cu", "2", false)]
    public void Without_pin_1_on_the_side_the_first_pin_is_its_first_pad_by_number(string pads, string side, string number, bool first)
    {
        var footprint = new KiCadFootprint
        {
            Reference = "X1",
            Pads = pads.Split(',')
                .Select(pad => pad.Split(':'))
                .Select(parts => new KiCadPad { Number = parts[0] == "~" ? null : parts[0], Center = new Point(0, 0), Layers = [parts.Length > 1 ? parts[1] : "F.Cu"] })
                .ToList(),
        };

        Assert.Equal(first, PictureTraces.IsFirstPin(footprint, footprint.Pads.First(p => p.Number == number), side));
    }

    // ---- What is drawn, beyond the fixture's first picture ----

    // Choosing U1 draws its net alone - not GND's pour - and on the top only as far as R1, not
    // C1's track; with A0 traced too, A0 is whole.
    [Fact]
    public void A_chosen_component_draws_its_own_net_as_far_as_it_runs_and_a_traced_one_whole()
    {
        PictureTraces top = this.Picture("Top (replica)");
        Point c1 = top.ToImage(new Point(50, 20));

        TraceDrawing chosen = top.Draw(PictureTracesTests.Set("U1"), PictureTracesTests.Set());
        TraceDrawing both = top.Draw(PictureTracesTests.Set("U1"), PictureTracesTests.Set("A0"));

        Assert.Empty(chosen.Marks.OfType<AreaMark>());
        Assert.Equal(
            [[top.ToImage(new Point(10, 10)), top.ToImage(new Point(20, 10))], [top.ToImage(new Point(20, 10)), top.ToImage(new Point(29, 10))]],
            chosen.Marks.OfType<LinesMark>().Last().Lines);
        Assert.Contains(both.Marks.OfType<PadMark>(), pad => pad.Center == c1);
    }

    // A via traced is a round spot its size.
    [Fact]
    public void A_traced_via_is_a_round_spot_its_size()
    {
        PictureTraces top = this.Picture("Top (replica)");
        PadMark via = top.Draw(PictureTracesTests.Set(), PictureTracesTests.Set("A0")).Marks.OfType<PadMark>().Single(pad => pad.Center == top.ToImage(new Point(45, 20)));

        Size size = PictureTracesTests.Drawn(via).Size;

        Assert.Equal(8, size.Width, precision: 6);
        Assert.Equal(8, size.Height, precision: 6);
    }

    // C1 is on the top only: chosen, the bottom picture marks no first pin of it.
    [Fact]
    public void A_component_on_the_other_side_has_no_first_pin_on_this_one()
    {
        PictureTraces bottom = this.Picture("Bottom (replica)");

        Assert.DoesNotContain(bottom.Draw(PictureTracesTests.Set("C1"), PictureTracesTests.Set()).Marks.OfType<PadMark>(), pad => pad.Framed);
    }

    // On the child sheet CNT1 is CNT too, the same wire: traced by both names it is drawn once.
    // A net the sheet does not have draws nothing.
    [Fact]
    public void A_sheets_wire_traced_by_both_its_names_is_drawn_once_and_a_net_it_lacks_draws_nothing()
    {
        TraceDrawing child = this.Picture("Child sheet").Draw(PictureTracesTests.Set(), PictureTracesTests.Set("CNT", "CNT1"));

        Assert.Single(Assert.IsType<LinesMark>(child.Marks.Single()).Lines);
        Assert.True(this.Picture("main").Draw(PictureTracesTests.Set(), PictureTracesTests.Set("NOPE")).IsEmpty);
    }

    // J1 on the top, its pad 2 through the board to a bottom track that runs to K1 (on the bottom
    // only) and on past it; an arc of SIG on the top; N1 and T1 on no net, T1's pad turned by no
    // number; EMPTY declared, on nothing.
    private const string ExtraBoard = """
        (kicad_pcb (version 20211014) (generator pcbnew)
          (net 0 "")
          (net 1 "SIG")
          (net 2 "EMPTY")
          (footprint "J" (layer "F.Cu") (at 10 10)
            (property "Reference" "J1")
            (pad "1" smd roundrect (at 0 0 30) (size 1 2) (layers "F.Cu") (net 1 "SIG"))
            (pad "2" thru_hole oval (at 6 0) (size 1 1) (layers "*.Cu") (net 1 "SIG")))
          (footprint "K" (layer "B.Cu") (at 30 10)
            (property "Reference" "K1")
            (pad "1" smd rect (at 0 0 45) (size 1.5 1.5) (layers "B.Cu") (net 1 "SIG")))
          (footprint "N" (layer "F.Cu") (at 10 20)
            (property "Reference" "N1")
            (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu")))
          (footprint "T" (layer "F.Cu") (at 20 15)
            (property "Reference" "T1")
            (pad "1" smd rect (at 0 0 NaN) (size 1 1) (layers "F.Cu")))
          (segment (start 16 10) (end 29.25 10) (width 0.25) (layer "B.Cu") (net 1))
          (segment (start 30.75 10) (end 40 10) (width 0.25) (layer "B.Cu") (net 1))
          (arc (start 8 12) (mid 9 13) (end 10 12) (width 0.3) (layer "F.Cu") (net 1))
        )
        """;

    // A component chosen that is on no net still has its first pin marked; a net on nothing,
    // traced, draws nothing.
    [Fact]
    public void A_component_on_no_net_still_has_its_first_pin_and_a_net_on_nothing_draws_nothing()
    {
        PictureTraces top = this.Extra("Top (replica)");

        PadMark pin = Assert.IsType<PadMark>(Assert.Single(top.Draw(PictureTracesTests.Set("N1"), PictureTracesTests.Set()).Marks));
        Assert.True(pin.Framed);
        Assert.Equal(top.ToImage(new Point(10, 20)), pin.Center);
        Assert.True(top.Draw(PictureTracesTests.Set(), PictureTracesTests.Set("EMPTY")).IsEmpty);
    }

    // Chosen on the top, J1's copper underneath runs to K1 and stops there.
    [Fact]
    public void A_chosen_components_copper_on_the_other_side_stops_at_the_next_component_there_too()
    {
        PictureTraces top = this.Extra("Top (replica)");

        LinesMark underneath = top.Draw(PictureTracesTests.Set("J1"), PictureTracesTests.Set()).Marks.OfType<LinesMark>().First();

        Assert.Equal([[top.ToImage(new Point(16, 10)), top.ToImage(new Point(29.25, 10))]], underneath.Lines);
    }

    // KiCad turns a pad against the clock and the screen with it, so a pad turned 30 degrees is
    // drawn at -30; on a mirrored picture the mirror turns it back.
    [Fact]
    public void A_pad_is_drawn_turned_as_on_the_board()
    {
        PictureTraces top = this.Extra("Top (replica)");
        PictureTraces bottom = this.Extra("Bottom (replica)");

        PadMark j1 = top.Draw(PictureTracesTests.Set("J1"), PictureTracesTests.Set()).Marks.OfType<PadMark>().Single(pad => pad.Framed);
        PadMark k1 = bottom.Draw(PictureTracesTests.Set("K1"), PictureTracesTests.Set()).Marks.OfType<PadMark>().Single(pad => pad.Framed);

        Assert.Equal(-30, PictureTracesTests.Drawn(j1).Degrees, precision: 6);
        Assert.Equal(45, PictureTracesTests.Drawn(k1).Degrees, precision: 6);
    }

    // T1's pad is turned by "NaN" - no number: it is drawn unturned.
    [Fact]
    public void A_pad_turned_by_no_number_is_drawn_unturned()
    {
        PictureTraces top = this.Extra("Top (replica)");

        PadMark t1 = Assert.IsType<PadMark>(Assert.Single(top.Draw(PictureTracesTests.Set("T1"), PictureTracesTests.Set()).Marks));

        Assert.Equal(0, PictureTracesTests.Drawn(t1).Degrees, precision: 6);
    }

    // Rectangles, rounded ones and trapezoids are drawn square-cornered; circles, ovals and the
    // rest round.
    [Theory]
    [InlineData("rect", true)]
    [InlineData(" RoundRect ", true)]
    [InlineData("trapezoid", true)]
    [InlineData("circle", false)]
    [InlineData("oval", false)]
    [InlineData("custom", false)]
    [InlineData(null, false)]
    public void A_pad_is_drawn_square_cornered_or_round_by_its_shape(string? shape, bool rectangular) =>
        Assert.Equal(rectangular, PictureTraces.IsRectangular(shape));

    [Fact]
    public void A_traced_arc_is_drawn_along_its_circle()
    {
        PictureTraces top = this.Extra("Top (replica)");

        List<LinesMark> lines = top.Draw(PictureTracesTests.Set(), PictureTracesTests.Set("SIG")).Marks.OfType<LinesMark>().ToList();
        List<Point> arc = WorldGeometry.ArcPoints(new Point(8, 12), new Point(9, 13), new Point(10, 12), 24).Select(top.ToImage).ToList();

        Assert.Contains(lines.SelectMany(mark => mark.Lines), line => line.SequenceEqual(arc));
    }

    private PictureTraces Extra(string name)
    {
        string path = Path.Combine(this.folder.Path, "extra.kicad_pcb");
        File.WriteAllText(path, PictureTracesTests.ExtraBoard);
        KiCadProject extra = KiCadProject.Load([("KiCad data/extra.kicad_pcb", path)]);

        var board = new BoardFile();
        var row = new SchematicRow { Name = name };
        board.Schematics.Add(row);

        if (name == "Bottom (replica)")
            board.KiCadCalibrations.Add(new KiCadCalibrationRow { Schematic = name, MirrorX = true });

        return PictureTraces.For(extra, board, row, PictureTracesTests.Image)!;
    }

    // How a pad mark draws, one point a pixel: its size, and how far it is turned on the screen,
    // in degrees clockwise. (Whether it is a rectangle or an ellipse the headless platform does
    // not tell: it records both alike.)
    private static (Size Size, double Degrees) Drawn(PadMark pad)
    {
        (Size, double) shape = default;

        UiTest.Run(() =>
        {
            var group = new DrawingGroup();

            using (DrawingContext context = group.Open())
                pad.Draw(context, 1);

            (GeometryDrawing drawing, Matrix turn) = PictureTracesTests.FirstShape(group, Matrix.Identity)!.Value;
            shape = (drawing.Geometry!.Bounds.Size, Math.Atan2(turn.M12, turn.M11) * 180 / Math.PI);
        });

        return shape;
    }

    private static (GeometryDrawing Drawing, Matrix Turn)? FirstShape(Drawing drawing, Matrix outer)
    {
        if (drawing is GeometryDrawing shape)
            return (shape, outer);

        if (drawing is not DrawingGroup group)
            return null;

        Matrix inner = (group.Transform?.Value ?? Matrix.Identity) * outer;

        foreach (Drawing child in group.Children)
        {
            if (PictureTracesTests.FirstShape(child, inner) is { } found)
                return found;
        }

        return null;
    }

    private static List<string> Names(NetGraph graph, HashSet<int> nodes) =>
        nodes.Select(i => graph.Nodes[i].Kind == NodeKind.Pad ? $"Pad {graph.ReferenceOf(graph.Nodes[i])}" : $"{graph.Nodes[i].Kind} {graph.Nodes[i].Index}")
            .Order(StringComparer.Ordinal)
            .ToList();
}
