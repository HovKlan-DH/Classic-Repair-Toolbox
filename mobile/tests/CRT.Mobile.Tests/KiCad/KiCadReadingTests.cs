using Avalonia;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// How a KiCad file is read - each rule the desktop CRT's KiCadRawProjectLoader reads by.
public sealed class KiCadReadingTests
{
    [Fact]
    public void Quoted_strings_lose_their_quotes_and_escapes_and_comments_are_passed_over()
    {
        SNode root = KiCadFixtures.Root("""
            (top ; a comment (
              (name "a \"quoted\" name") bare-atom (empty ""))
            """);

        Assert.Equal("a \"quoted\" name", root.ChildValue("name"));
        Assert.Equal("bare-atom", root.Arg(1));
        Assert.Equal(string.Empty, root.ChildValue("empty"));
    }

    // An embedded picture is passed over unread - parentheses inside its strings included, a
    // quoted "(" or ")" counting as one, as the desktop's tokens count it - and what follows it
    // is read as usual.
    [Fact]
    public void A_data_list_is_passed_over_and_the_file_reads_on_after_it()
    {
        SNode root = KiCadFixtures.Root("""(top (picture (data "( ( (" "(" ")" ab) x) (after 1))""");
        SNode picture = root.Child("picture")!;

        Assert.Equal("data", picture.Child("data")!.Items.Single().Atom);
        Assert.Equal("x", picture.Arg(1));
        Assert.Equal("1", root.ChildValue("after"));
    }

    // Inside the data: lists nest, a comment's ")" closes nothing, an escaped quote ends no
    // string, and a string counts as a parenthesis only when it is that one character - a quoted
    // "(" closed by a real ")", a real "(" by a quoted ")"; "a" and "(x" count as nothing.
    [Fact]
    public void A_data_list_counts_its_lists_comments_and_strings_as_the_desktop_does()
    {
        SNode root = KiCadFixtures.Root("""
            (top (picture (data "abc" (nested (deeper)) ; a ) in a comment
              "\")" "a" "(" xyz) (y ")" "(x") x) (after 1))
            """);
        SNode picture = root.Child("picture")!;

        Assert.Equal("data", picture.Child("data")!.Items.Single().Atom);
        Assert.Equal(3, picture.Items.Count);
        Assert.Equal("x", picture.Arg(1));
        Assert.Equal("1", root.ChildValue("after"));
    }

    [Fact]
    public void Lists_nested_past_the_limit_are_refused_rather_than_ending_the_app()
    {
        string deep = new string('(', SExpression.MaximumDepth + 1) + "x" + new string(')', SExpression.MaximumDepth + 1);

        InvalidDataException refused = Assert.Throws<InvalidDataException>(() => SExpression.Parse(new StringReader(deep)));
        Assert.Equal("KiCad lists nested more than [1000] deep", refused.Message);
    }

    // The reader fills a 16 K buffer at a time: an atom across its end reads whole, one longer
    // than it too, and one that ends the file.
    [Fact]
    public void An_atom_across_the_readers_buffer_or_at_the_files_end_reads_whole()
    {
        string longer = new('x', 20_000);
        string text = new string(' ', (16 * 1024) - 4) + "abcdefgh " + longer + " end";

        Assert.Equal(["abcdefgh", longer, "end"], SExpression.Parse(new StringReader(text)).Select(node => node.Atom));
    }

    // An empty list has no head, nor does nothing; the arguments are the atoms after the head,
    // blank ones and lists left out.
    [Fact]
    public void A_lists_head_and_arguments_leave_out_what_is_not_there()
    {
        SNode root = KiCadFixtures.Root("""(top () (layers "F.Cu" "" "  " (x) "B.Cu"))""");

        Assert.Null(root.Items[1].Head());
        Assert.Null(((SNode?)null).Head());
        Assert.Equal(["F.Cu", "B.Cu"], root.Child("layers").Args());
        Assert.Empty(((SNode?)null).Args());
    }

    // A file's root is its first list of that kind, in any case; a file without one has none. A
    // file saved as UTF-16, its byte order mark saying so, reads as well.
    [Fact]
    public void A_files_root_is_its_first_list_of_that_kind_and_a_file_without_one_has_none()
    {
        using var folder = new TempFolder();
        string path = Path.Combine(folder.Path, "board.kicad_pcb");
        File.WriteAllText(path, "(other 1) (KICAD_PCB (version 2)) (kicad_pcb (version 3))");
        string wide = Path.Combine(folder.Path, "wide.kicad_pcb");
        File.WriteAllText(wide, "(kicad_pcb (version 4))", System.Text.Encoding.Unicode);

        Assert.Equal("2", SExpression.ReadRoot(path, "kicad_pcb")!.ChildValue("version"));
        Assert.Null(SExpression.ReadRoot(path, "kicad_sch"));
        Assert.Equal("4", SExpression.ReadRoot(wide, "kicad_pcb")!.ChildValue("version"));
    }

    // Cancelled, reading stops at the first list.
    [Fact]
    public void Reading_cancelled_stops_at_the_first_list() =>
        Assert.Throws<OperationCanceledException>(() => SExpression.Parse(new StringReader("(kicad_pcb (version 4))"), new CancellationToken(canceled: true)));

    [Fact]
    public void A_pads_place_turns_with_its_footprint_and_its_net_is_read_by_name()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb();
        KiCadFootprint r1 = pcb.Footprints.Single(f => f.Reference == "R1");

        Assert.Equal(new Point(29, 10), KiCadReadingTests.Rounded(r1.Pads[0].Center!.Value));
        Assert.Equal(new Point(31, 10), KiCadReadingTests.Rounded(r1.Pads[1].Center!.Value));
        Assert.Equal(90, r1.Pads[0].Rotation);
        Assert.Equal("GND", r1.Pads[1].Net!.Name);
        Assert.Equal("~{RESET}", pcb.Footprints.Single(f => f.Reference == "U1").Pads[1].Net!.NormalizedName);
    }

    [Fact]
    public void Tracks_and_vias_name_their_net_by_its_number()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb();

        Assert.All(pcb.Segments.Take(2), segment => Assert.Equal("A0", segment.Net!.Name));
        Assert.Equal("GND", pcb.Vias[1].Net!.Name);
        Assert.Equal("GND", pcb.Zones.Single().Net!.Name);
        Assert.Equal(["B.Cu"], pcb.Zones.Single().Layers);
        Assert.Equal([0, 1, 2, 3, 4], pcb.ByNetId["3"].Segments);
        Assert.Equal([0], pcb.ByNetId["3"].Vias);
        Assert.Equal(3, pcb.ByNetId["3"].Pads.Count);
    }

    // What every saved calibration is relative to: everything drawn - pads by their size.
    [Fact]
    public void The_boards_world_bounds_hold_every_track_via_pad_and_pour()
    {
        Rect bounds = KiCadFixtures.ReadPcb().WorldBounds;

        Assert.Equal(9.2, bounds.Left, precision: 6);
        Assert.Equal(9.2, bounds.Top, precision: 6);
        Assert.Equal(50.5, bounds.Right, precision: 6);
        Assert.Equal(20.5, bounds.Bottom, precision: 6);
    }

    // KiCad 5: "module", and nets numbered, unquoted.
    [Fact]
    public void An_older_boards_modules_and_numbered_nets_read()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb("""
            (kicad_pcb (version 20171130)
              (net 0 "")
              (net 1 GND)
              (module R_0805 (layer F.Cu) (at 5 5)
                (fp_text reference R9 (at 0 0))
                (pad 1 smd rect (at 0 0) (size 1 1) (layers F.Cu) (net 1 GND))
                (pad 2 smd rect (at 2 0) (size 1 1) (layers F.Cu)))
              (segment (start 5 5) (end 9 5) (width 0.25) (layer F.Cu) (net 1)))
            """);

        Assert.Equal("R9", pcb.Footprints.Single().Reference);
        Assert.Equal("GND", pcb.Segments.Single().Net!.Name);
        Assert.Null(pcb.Footprints.Single().Pads[1].Net);
        Assert.True(pcb.Nets.Single(n => n.Id == "0").IsNoNet);
    }

    // KiCad 10: a net named, never numbered - its name is its id.
    [Fact]
    public void A_KiCad_10_boards_named_nets_read()
    {
        KiCadPcb pcb = KiCadFixtures.ReadPcb("""
            (kicad_pcb (version 20260206)
              (footprint "R" (layer "F.Cu") (at 5 5) (property "Reference" "R1")
                (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net "Earth")))
              (segment (start 5 5) (end 9 5) (width 0.25) (layer "F.Cu") (net "Earth")))
            """);

        Assert.Equal("Earth", pcb.Segments.Single().Net!.Id);
        Assert.Equal("Earth", pcb.Segments.Single().Net!.Name);
        Assert.Single(pcb.ByNetId["Earth"].Pads);
    }

    [Fact]
    public void A_sheets_labels_and_power_symbols_name_its_nets_but_the_bounds_leave_power_out()
    {
        KiCadSheet sheet = KiCadSheet.Read(KiCadFixtures.Root(KiCadFixtures.MainSheet), "main.kicad_sch", null);

        Assert.Equal("main", sheet.DisplayName);
        Assert.Equal(["A0", "CNT"], sheet.Labels.Select(l => l.Text));
        Assert.Equal(new Point(55, 50), sheet.PowerLabels.Single(l => l.Text == "GND").At);
        Assert.Equal(new Rect(10, 10, 90, 95), sheet.WorldBounds);
        Assert.Equal("Child sheet", sheet.Children.Single().SheetName);
        Assert.Equal("CNT1", sheet.Children.Single().Pins.Single().NormalizedName);
    }

    // A library symbol is drawn Y up; turned and then mirrored on the sheet (KiCadSymbolPlacement).
    [Theory]
    [InlineData(0, null, 1, -2)]
    [InlineData(90, null, -2, -1)]
    [InlineData(180, null, -1, 2)]
    [InlineData(270, null, 2, 1)]
    [InlineData(0, "x", 1, 2)]
    [InlineData(0, "y", -1, -2)]
    public void A_symbols_point_lands_on_the_sheet_turned_then_mirrored(double angle, string? mirror, double x, double y)
    {
        Assert.Equal(new Point(100 + x, 100 + y), KiCadSheet.OnSheet(new Point(1, 2), new Point(100, 100), angle, mirror));
    }

    [Theory]
    [InlineData("/I{slash}O/Serial Bus/CNT", "CNT")]
    [InlineData(" A0 ", "A0")]
    [InlineData("/CPU/~{RESET}", "~{RESET}")]
    [InlineData("/RESET", "RESET")]
    [InlineData(null, "")]
    public void A_nets_name_is_matched_by_its_last_part(string? name, string normalized)
    {
        Assert.Equal(normalized, NetNames.Normalize(name));
    }

    [Theory]
    [InlineData("~{RESET}", "/RESET")]
    [InlineData("R/~{W}", "R//W")]
    [InlineData("A{slash}B", "A/B")]
    [InlineData("~", "")]
    [InlineData(null, "")]
    public void A_nets_name_is_shown_with_a_slash_for_KiCads_overbar(string? name, string shown)
    {
        Assert.Equal(shown, NetNames.Readable(name));
    }

    private static Point Rounded(Point point) => new(Math.Round(point.X, 6), Math.Round(point.Y, 6));
}
