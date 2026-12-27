using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// Characterisation tests for KiCadRawProjectLoader - the S-expression parser that turns raw
// .kicad_pcb / .kicad_sch files into the model the Schematics overlay draws from. Everything
// the interactive trace overlay renders comes out of here, so a silent regression in this
// parser shows up as traces in the wrong place rather than as an error.
//
// These drive the parser through the real LoadAsync entry point with fixture files on disk (see
// KiCadFixtures.cs for the inputs) - but for its cancellation, asked of the nested parser itself.
public sealed class KiCadRawProjectLoaderTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    private Task<KiCadProjectRoot?> LoadAsync(params string[] paths) =>
        KiCadRawProjectLoader.LoadAsync(paths);

    private string WritePcb(string content = null!, string name = "board.kicad_pcb") =>
        this.thisWorkspace.WriteFile(name, content ?? KiCadFixtures.Pcb);

    // ###########################################################################################
    // *** A parse nobody wants any more stops part of the way (code review, 2026-11-16). *** Read as it is parsed, a 45 MB PCB
    // was parsed to its end for a board already left; the token is asked at every list. Here the reader cancels once part of
    // the text is read, and the rest is never read.
    // ###########################################################################################
    [Fact]
    public void A_parse_cancelled_part_of_the_way_stops_and_reads_no_further()
    {
        string text = "(kicad_pcb " + string.Concat(Enumerable.Repeat("(segment (start 0 0) (end 1 1) (width 0.25)) ", 20000)) + ")";
        using var cancellation = new CancellationTokenSource();
        var reader = new CancellingReader(text, cancelAfter: text.Length / 4, cancellation);

        Assert.ThrowsAny<OperationCanceledException>(() => KiCadRawProjectLoader.SExpressionParser.Parse(reader, cancellation.Token));
        Assert.False(reader.ReachedTheEnd);
    }

    // ###########################################################################################
    // *** NESTED DEEPER THAN KiCAD EVER WRITES, A FILE IS REFUSED - NOT A STACK OVERFLOW (code review, 2026-12-07,
    // Security). *** The parser went one call deeper per "(", and a stack overflow ends the process whatever catches it.
    // Past MaximumDepth lists it is an InvalidDataException, which KiCadProjectLoader logs as a file that cannot be read;
    // anything a real file holds (KiCad nests some 15 deep) parses as before.
    // ###########################################################################################
    [Fact]
    public void A_file_nested_far_too_deep_is_refused_and_one_nested_as_deep_as_allowed_parses()
    {
        int allowed = KiCadRawProjectLoader.SExpressionParser.MaximumDepth;
        string tooDeep = new string('(', 1_000_000) + new string(')', 1_000_000);
        string deepest = new string('(', allowed) + "x" + new string(')', allowed);

        Assert.Throws<InvalidDataException>(() => KiCadRawProjectLoader.SExpressionParser.Parse(new StringReader(tooDeep)));
        Assert.Throws<InvalidDataException>(() => KiCadRawProjectLoader.SExpressionParser.Parse(new StringReader("(" + deepest + ")")));

        KiCadRawProjectLoader.SExpressionNode node = Assert.Single(KiCadRawProjectLoader.SExpressionParser.Parse(new StringReader(deepest)));
        for (int depth = 1; depth < allowed; depth++)
        {
            node = Assert.Single(node.Items);
        }

        Assert.Equal("x", Assert.Single(node.Items).Atom);
    }

    // A reader that cancels once `cancelAfter` characters are read, and says whether it was read to its end.
    private sealed class CancellingReader(string text, int cancelAfter, CancellationTokenSource cancellation) : TextReader
    {
        private int thisAt;

        public bool ReachedTheEnd { get; private set; }

        public override int Read(char[] buffer, int index, int count)
        {
            int taken = Math.Min(count, text.Length - this.thisAt);

            if (taken <= 0)
            {
                this.ReachedTheEnd = true;
                return 0;
            }

            text.CopyTo(this.thisAt, buffer, index, taken);
            this.thisAt += taken;

            if (this.thisAt >= cancelAfter)
                cancellation.Cancel();

            return taken;
        }
    }

    // --------------------------------------------------------------- file selection

    [Fact]
    public async Task LoadAsync_returns_null_when_no_usable_file_was_given()
    {
        Assert.Null(await this.LoadAsync());
    }

    [Fact]
    public async Task LoadAsync_skips_a_missing_file_instead_of_throwing()
    {
        // A board can reference a KiCad file that was never contributed.
        Assert.Null(await this.LoadAsync(Path.Combine(this.thisWorkspace.Root, "nope.kicad_pcb")));
    }

    [Fact]
    public async Task LoadAsync_ignores_files_with_an_unsupported_extension()
    {
        string txt = this.thisWorkspace.WriteFile("notes.txt", KiCadFixtures.Pcb);
        Assert.Null(await this.LoadAsync(txt));
    }

    [Fact]
    public async Task LoadAsync_deduplicates_the_same_file_listed_twice()
    {
        string pcb = this.WritePcb();

        KiCadProjectRoot? root = await this.LoadAsync(pcb, pcb);

        Assert.NotNull(root);
        Assert.Single(root!.Pcb);
    }

    [Fact]
    public async Task LoadAsync_expands_a_kicad_pro_file_to_its_sibling_pcb_and_schematic()
    {
        // Boards usually reference the project file; the loader finds the matching board and
        // schematic beside it by base name.
        this.thisWorkspace.WriteFile("board.kicad_pcb", KiCadFixtures.Pcb);
        this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);
        string pro = this.thisWorkspace.WriteFile("board.kicad_pro", "{}");

        KiCadProjectRoot? root = await this.LoadAsync(pro);

        Assert.NotNull(root);
        Assert.Single(root!.Pcb);
        Assert.Single(root.Schematics);
    }

    [Fact]
    public async Task LoadAsync_reports_the_source_filename_on_the_pcb()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(name: "c64-250407.kicad_pcb"));

        Assert.Equal("c64-250407.kicad_pcb", root!.Pcb[0].Filename);
    }

    [Fact]
    public async Task LoadAsync_marks_a_successful_load_as_ok()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());
        Assert.True(root!.Ok);
    }

    // ###########################################################################################
    // AN EMBEDDED PICTURE IS PASSED OVER, NOTHING ELSE (2026-11-16, performance walkthrough): a "(data ...)" list -
    // the picture's base64, 86% of Open128's PCB - is no longer parsed into strings. What comes after it is read as
    // before: the same nets, footprints, pads and tracks as the board without the picture. A quoted "(" and ")" in the
    // data count as real ones, as they always did (KiCadSExpressionTokens).
    // ###########################################################################################
    [Fact]
    public async Task A_pcb_with_an_embedded_picture_reads_as_the_same_pcb_without_it()
    {
        string withPicture = KiCadFixtures.Pcb.Insert(
            KiCadFixtures.Pcb.IndexOf('\n') + 1,
            "  (image (at 10 20) (layer \"F.SilkS\") (data \"iVBORw0KGgo=\" \"(\" \")\" \"AAAA\\\"BBBB\" |KLUv/QBY|) (uuid \"u\"))\n");

        KiCadPcb plain = (await this.LoadAsync(this.WritePcb(name: "plain.kicad_pcb")))!.Pcb[0];
        KiCadPcb pictured = (await this.LoadAsync(this.WritePcb(withPicture, "pictured.kicad_pcb")))!.Pcb[0];

        Assert.Equal(plain.Nets.List.Select(net => net.Name), pictured.Nets.List.Select(net => net.Name));
        Assert.Equal(plain.Footprints.Select(footprint => footprint.Reference), pictured.Footprints.Select(footprint => footprint.Reference));
        Assert.Equal(plain.Footprints.Sum(footprint => footprint.Pads.Count), pictured.Footprints.Sum(footprint => footprint.Pads.Count));
        Assert.Equal(plain.Routing.Segments.Count, pictured.Routing.Segments.Count);
        Assert.NotEmpty(pictured.Footprints);
    }

    // ------------------------------------------------------------------------- nets

    [Fact]
    public async Task Nets_are_collected_and_ordered_by_id()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        var nets = root!.Pcb[0].Nets.List;

        Assert.Equal(3, nets.Count);
        Assert.Equal(new[] { "0", "1", "2" }, nets.Select(n => n.Id));
        Assert.Equal("GND", nets.Single(n => n.Id == "1").Name);
    }

    [Fact]
    public async Task A_hierarchical_net_name_is_normalised_to_its_last_segment()
    {
        // "/Sheet1/CLK" is the same signal as "CLK" for highlighting purposes.
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadNetRef clk = root!.Pcb[0].Nets.List.Single(n => n.Id == "2");

        Assert.Equal("/Sheet1/CLK", clk.Name);
        Assert.Equal("CLK", clk.NormalizedName);
    }

    [Fact]
    public async Task A_flat_net_name_is_left_alone_by_normalisation()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadNetRef gnd = root!.Pcb[0].Nets.List.Single(n => n.Id == "1");
        Assert.Equal("GND", gnd.NormalizedName);
    }

    // ###########################################################################################
    // *** KiCad's "NO NET" IS MARKED - AND ONLY IT (code review, 2026-10-10). *** An older file
    // declares it (net 0 ""), and a net with no name is named by its number, so it reads as id "0",
    // name "0" - exactly like a KiCad 9 net NAMED "0" (net "0"), which a net-name list must keep.
    // The declared blank name is what tells them apart. A track on net 0 keeps the mark.
    // ###########################################################################################
    [Fact]
    public async Task An_older_files_declared_net_0_is_marked_as_no_net()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb("""
            (kicad_pcb (version 20221018) (generator pcbnew)
              (net 0 "")
              (net 1 "GND")
              (segment (start 0 0) (end 1 1) (width 0.25) (layer "F.Cu") (net 0))
            )
            """));

        KiCadNetRef noNet = root!.Pcb[0].Nets.List.Single(n => n.Id == "0");

        Assert.Equal("0", noNet.Name);
        Assert.True(noNet.IsNoNet);
        Assert.False(root.Pcb[0].Nets.List.Single(n => n.Id == "1").IsNoNet);
    }

    [Fact]
    public async Task A_KiCad_9_net_named_0_is_a_net_like_any_other()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb("""
            (kicad_pcb (version 20241229) (generator "pcbnew")
              (footprint "Resistor_SMD:R_0805" (layer "F.Cu")
                (at 100 50)
                (property "Reference" "R1")
                (pad "1" smd rect (at 0 0) (size 1 1) (layers "F.Cu") (net "0"))
                (pad "2" smd rect (at 2 0) (size 1 1) (layers "F.Cu") (net "VCC"))
              )
            )
            """));

        KiCadNetRef ground = root!.Pcb[0].Nets.List.Single(n => n.Name == "0");

        Assert.False(ground.IsNoNet);
        Assert.False(root.Pcb[0].Nets.List.Single(n => n.Name == "VCC").IsNoNet);
    }

    // ------------------------------------------------------------------- footprints

    [Fact]
    public async Task A_footprint_reference_is_read_from_fp_text()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbFootprint footprint = Assert.Single(root!.Pcb[0].Footprints);
        Assert.Equal("U1", footprint.Reference);
        Assert.Equal("F.Cu", footprint.Layer);
        Assert.Equal(2, footprint.Pads.Count);
    }

    [Fact]
    public async Task A_footprint_reference_is_also_read_from_a_kicad7_property()
    {
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbWithPropertyReference));

        Assert.Equal("R1", Assert.Single(root!.Pcb[0].Footprints).Reference);
    }

    [Fact]
    public async Task A_legacy_module_node_is_treated_as_a_footprint()
    {
        // Older .kicad_pcb files use (module ...) rather than (footprint ...).
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbWithLegacyModule));

        KiCadPcbFootprint footprint = Assert.Single(root!.Pcb[0].Footprints);
        Assert.Equal("U9", footprint.Reference);
        Assert.Single(footprint.Pads);
    }

    [Fact]
    public async Task A_pad_absolute_centre_is_the_footprint_origin_plus_the_pad_offset()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbPad pad1 = root!.Pcb[0].Footprints[0].Pads.Single(p => p.Number == "1");

        Assert.NotNull(pad1.AbsoluteCenter);
        Assert.Equal(100 - 3.81, pad1.AbsoluteCenter!.X, precision: 9);
        Assert.Equal(50 - 7.62, pad1.AbsoluteCenter.Y, precision: 9);
    }

    [Fact]
    public async Task A_pad_on_a_bottom_layer_footprint_keeps_the_offset_the_file_stores()
    {
        // KiCad bakes the flip into the stored pad coordinates the moment a footprint is moved to
        // the back, so a bottom-side pad needs no mirroring here - it is already in board space.
        // Mirroring it again moved every back-side pad off its own tracks; on the one bottom-side
        // footprint in the shipped boards (Open128's RGBI connector) the mirrored pads landed
        // 8-20 mm away from the track ends they are soldered to, while the stored coordinates
        // land exactly on them. Flipping the whole view for a bottom-side photo is a separate,
        // view-level concern and is handled by the calibration mirror flags.
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbBottomLayerFootprint));

        KiCadPcbPad pad = root!.Pcb[0].Footprints[0].Pads[0];

        Assert.Equal(100 + 5, pad.AbsoluteCenter!.X, precision: 9);
        Assert.Equal(100 + 3, pad.AbsoluteCenter.Y, precision: 9);
    }

    [Fact]
    public async Task A_pad_rotation_is_captured_as_the_absolute_angle_the_file_states()
    {
        // A pad's (at x y angle) mixes frames: x/y are footprint-local and unrotated, but the angle
        // is absolute - KiCad has already added the parent footprint's rotation into it. So the
        // loader must store the angle verbatim and must not add the footprint angle a second time.
        // Every pad below sits in a footprint rotated 90 degrees.
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbRotatedPads));

        System.Collections.Generic.List<KiCadPcbPad> pads = root!.Pcb[0].Footprints[0].Pads;

        Assert.Equal(90, pads.Single(pad => pad.Number == "1").RotationDegrees, precision: 9);
        Assert.Equal(90, pads.Single(pad => pad.Number == "2").RotationDegrees, precision: 9);
        Assert.Equal(180, pads.Single(pad => pad.Number == "3").RotationDegrees, precision: 9);
    }

    [Fact]
    public async Task A_pad_with_no_stated_angle_has_no_rotation()
    {
        // Most pads omit the third value in (at ...) entirely, and those must stay axis-aligned
        // rather than inheriting anything from the footprint they sit in.
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbRotatedPads));

        KiCadPcbPad pad4 = root!.Pcb[0].Footprints[0].Pads.Single(pad => pad.Number == "4");

        Assert.Equal(0, pad4.RotationDegrees, precision: 9);
    }

    [Fact]
    public async Task A_rotated_pad_keeps_the_size_the_file_states_rather_than_swapping_it()
    {
        // The size is stated in the pad's own frame and stays that way; orientation is carried by
        // the rotation alone. Swapping width and height here instead would double-rotate the pad
        // once the renderer applies that rotation.
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbRotatedPads));

        KiCadPcbPad pad1 = root!.Pcb[0].Footprints[0].Pads.Single(pad => pad.Number == "1");

        Assert.Equal(2, pad1.Size!.X, precision: 9);
        Assert.Equal(0.8, pad1.Size.Y, precision: 9);
    }

    [Fact]
    public async Task A_pad_on_a_rotated_footprint_rotates_about_the_footprint_origin()
    {
        // KiCad uses a Y-down angle convention, so +90 degrees sends +X to -Y.
        KiCadProjectRoot? root = await this.LoadAsync(
            this.WritePcb(KiCadFixtures.PcbRotatedFootprint));

        KiCadPcbPad pad = root!.Pcb[0].Footprints[0].Pads[0];

        Assert.Equal(100, pad.AbsoluteCenter!.X, precision: 6);
        Assert.Equal(90, pad.AbsoluteCenter.Y, precision: 6);
    }

    [Fact]
    public async Task Pad_shape_size_layers_and_net_are_captured()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbPad pad1 = root!.Pcb[0].Footprints[0].Pads.Single(p => p.Number == "1");

        Assert.Equal("rect", pad1.Shape);
        Assert.Equal(1.6, pad1.Size!.X, precision: 9);
        Assert.Equal(1.6, pad1.Size.Y, precision: 9);
        Assert.Equal(new[] { "*.Cu", "*.Mask" }, pad1.Layers);
        Assert.Equal("1", pad1.Net!.Id);
        Assert.Equal("GND", pad1.Net.Name);
    }

    [Fact]
    public async Task A_pad_net_name_falls_back_to_the_board_net_table()
    {
        // The pad here carries an inline name, so also prove the normalised form survives.
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbPad pad2 = root!.Pcb[0].Footprints[0].Pads.Single(p => p.Number == "2");

        Assert.Equal("2", pad2.Net!.Id);
        Assert.Equal("CLK", pad2.Net.NormalizedName);
    }

    // ------------------------------------------------------- hierarchical sheets

    // A hierarchical KiCad design keeps its child sheets in the same folder as the root sheet, so
    // the board folder listing hands the loader both files. Treating each of them as a root sheet
    // used to load every child twice - and the two copies disagreed about their own name, because a
    // sheet reached through its parent is named by that parent's "Sheetname" while a sheet loaded
    // standalone falls back to its filename. That name is what a contributor copies into the board
    // workbook's "CAD name" column, so the duplicate was a data-entry trap and not just wasted work.

    [Fact]
    public async Task A_child_sheet_listed_beside_its_parent_is_loaded_only_once()
    {
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        string child = this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(parent, child);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Equal(
            new[] { "child.kicad_sch", "root.kicad_sch" },
            root.Schematics.Select(schematic => schematic.Filename).OrderBy(name => name).ToArray());
    }

    [Fact]
    public async Task A_child_sheet_is_named_by_its_parent_rather_than_by_its_filename()
    {
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        string child = this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(parent, child);

        Assert.Equal(
            new[] { "Power supply", "root" },
            root!.Project.Views.Select(view => view.DisplayName).OrderBy(name => name).ToArray());
    }

    [Fact]
    public async Task A_child_sheet_keeps_its_parents_name_even_when_it_is_listed_first()
    {
        // The board folder is listed alphabetically, so "child.kicad_sch" reaches the loader before
        // "root.kicad_sch". Order must not decide which name a sheet ends up with.
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        string child = this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(child, parent);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Contains(root.Project.Views, view => view.DisplayName == "Power supply");
        Assert.DoesNotContain(root.Project.Views, view => view.DisplayName == "child");
    }

    [Fact]
    public async Task The_root_sheet_is_loaded_first_so_page_ordinals_start_at_it()
    {
        // A board whose "CAD name" column is blank falls back to matching "Schematics #1 of 2" by
        // page ordinal, which indexes the schematic views in load order. Page 1 must be the root
        // sheet, not whichever child happened to sort first on disk.
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        string child = this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(child, parent);

        Assert.Equal("root.kicad_sch", root!.Schematics[0].Filename);
        Assert.Equal("child.kicad_sch", root.Schematics[1].Filename);
    }

    [Fact]
    public async Task A_child_sheet_that_was_not_listed_is_still_loaded_from_disk()
    {
        // Only the root sheet is handed to the loader; the child must still be followed and named.
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(parent);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Contains(root.Project.Views, view => view.DisplayName == "Power supply");
    }

    // ###########################################################################################
    // *** A CHILD SHEET IS READ ONLY FROM THE BOARD'S OWN KiCad FILES (security review,
    // 2026-10-11). *** A sheet names its child by a path written INSIDE the file, and a contributed
    // file can write any path there. A "Sheetfile" of "//server/share/x.kicad_sch" made every
    // Windows CRT that showed the board open an SMB connection to that server - handing it the
    // user's NTLM hash - with no click beyond picking the board. A child is now followed only when
    // it is one of the files the loader was handed, or a .kicad_sch inside its parent's own folder.
    //
    // These name a real LOCAL file outside the folder, never a network path, so a regression fails
    // here without reaching out to anything.
    // ###########################################################################################
    [Fact]
    public async Task A_child_sheet_named_by_an_absolute_path_is_not_read()
    {
        string outside = this.thisWorkspace.WriteFile(
            Path.Combine("elsewhere", "outside.kicad_sch"), KiCadFixtures.SchematicChildSheet);

        string parent = this.thisWorkspace.WriteFile(
            Path.Combine("KiCad data", "root.kicad_sch"),
            KiCadFixtures.SchematicRootWithChildSheet.Replace("child.kicad_sch", outside.Replace('\\', '/')));

        KiCadProjectRoot? root = await this.LoadAsync(parent);

        Assert.Equal("root.kicad_sch", Assert.Single(root!.Schematics).Filename);
    }

    [Fact]
    public async Task A_child_sheet_named_by_a_path_leading_out_of_its_folder_is_not_read()
    {
        this.thisWorkspace.WriteFile(Path.Combine("elsewhere", "outside.kicad_sch"), KiCadFixtures.SchematicChildSheet);

        string parent = this.thisWorkspace.WriteFile(
            Path.Combine("KiCad data", "root.kicad_sch"),
            KiCadFixtures.SchematicRootWithChildSheet.Replace("child.kicad_sch", "../elsewhere/outside.kicad_sch"));

        KiCadProjectRoot? root = await this.LoadAsync(parent);

        Assert.Equal("root.kicad_sch", Assert.Single(root!.Schematics).Filename);
    }

    // The two ways a real project's child IS reached stay open: a page in a sub-folder that the
    // loader was not handed, and a page the loader WAS handed, however the parent spells the way to it.
    [Fact]
    public async Task A_child_sheet_in_a_sub_folder_of_its_parent_is_still_read()
    {
        string parent = this.thisWorkspace.WriteFile(
            "root.kicad_sch",
            KiCadFixtures.SchematicRootWithChildSheet.Replace("child.kicad_sch", "Pages/child.kicad_sch"));

        this.thisWorkspace.WriteFile(Path.Combine("Pages", "child.kicad_sch"), KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(parent);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Contains(root.Project.Views, view => view.DisplayName == "Power supply");
    }

    [Fact]
    public async Task A_child_sheet_the_loader_was_handed_is_followed_even_through_dot_dot()
    {
        string parent = this.thisWorkspace.WriteFile(
            Path.Combine("Main", "root.kicad_sch"),
            KiCadFixtures.SchematicRootWithChildSheet.Replace("child.kicad_sch", "../Pages/child.kicad_sch"));

        string child = this.thisWorkspace.WriteFile(Path.Combine("Pages", "child.kicad_sch"), KiCadFixtures.SchematicChildSheet);

        KiCadProjectRoot? root = await this.LoadAsync(parent, child);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Contains(root.Project.Views, view => view.DisplayName == "Power supply");
    }

    [Fact]
    public async Task Sheets_that_only_reference_each_other_are_still_loaded_once_each()
    {
        // Neither file is a root, so a walk that only starts from root sheets would load nothing.
        // Every sheet must survive, and the cycle must not recurse forever.
        string a = this.thisWorkspace.WriteFile("cycleA.kicad_sch", KiCadFixtures.SchematicCycleA);
        string b = this.thisWorkspace.WriteFile("cycleB.kicad_sch", KiCadFixtures.SchematicCycleB);

        KiCadProjectRoot? root = await this.LoadAsync(a, b);

        Assert.Equal(2, root!.Schematics.Count);
        Assert.Equal(
            new[] { "cycleA.kicad_sch", "cycleB.kicad_sch" },
            root.Schematics.Select(schematic => schematic.Filename).OrderBy(name => name).ToArray());
    }

    [Fact]
    public async Task Every_loaded_schematic_gets_exactly_one_view_so_the_log_can_name_it()
    {
        // The startup log prints one "Display name" line per view, grouped by source file, and that
        // is where a contributor reads the value for the workbook's "CAD name" column. One view per
        // schematic is what makes that listing complete and unambiguous.
        string parent = this.thisWorkspace.WriteFile("root.kicad_sch", KiCadFixtures.SchematicRootWithChildSheet);
        string child = this.thisWorkspace.WriteFile("child.kicad_sch", KiCadFixtures.SchematicChildSheet);
        string pcb = this.WritePcb();

        KiCadProjectRoot? root = await this.LoadAsync(pcb, parent, child);

        var schematicViews = root!.Project.Views
            .Where(view => view.Type == "schematic")
            .ToList();

        Assert.Equal(root.Schematics.Count, schematicViews.Count);
        Assert.Equal(
            schematicViews.Count,
            schematicViews.Select(view => view.DisplayName).Distinct(StringComparer.OrdinalIgnoreCase).Count());

        // Two PCB views (top and bottom) plus one per schematic.
        Assert.Equal((root.Pcb.Count * 2) + root.Schematics.Count, root.Project.Views.Count);
    }

    // ---------------------------------------------------------------------- routing

    [Fact]
    public async Task Track_segments_are_parsed_with_geometry_layer_and_net()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        var segments = root!.Pcb[0].Routing.Segments;

        Assert.Equal(2, segments.Count);

        KiCadPcbSegment first = segments[0];
        Assert.Equal(100, first.Start!.X);
        Assert.Equal(50, first.Start.Y);
        Assert.Equal(110, first.End!.X);
        Assert.Equal(50, first.End.Y);
        Assert.Equal(0.25, first.Width);
        Assert.Equal("F.Cu", first.Layer);
        Assert.Equal("1", first.Net!.Id);
    }

    [Fact]
    public async Task Segments_keep_their_layer_so_top_and_bottom_can_be_drawn_apart()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        var layers = root!.Pcb[0].Routing.Segments.Select(s => s.Layer).ToList();
        Assert.Equal(new[] { "F.Cu", "B.Cu" }, layers);
    }

    [Fact]
    public async Task Vias_are_parsed_with_position_size_layers_and_net()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbVia via = Assert.Single(root!.Pcb[0].Routing.Vias);

        Assert.Equal(105, via.At!.X);
        Assert.Equal(55, via.At.Y);
        Assert.Equal(0.8, via.Size);
        Assert.Equal(new[] { "F.Cu", "B.Cu" }, via.Layers);
        Assert.Equal("1", via.Net!.Id);
    }

    [Fact]
    public async Task Arcs_are_parsed_with_all_three_control_points()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbArc arc = Assert.Single(root!.Pcb[0].Routing.Arcs);

        Assert.Equal(120, arc.Start!.X);
        Assert.Equal(122, arc.Mid!.X);
        Assert.Equal(124, arc.End!.X);
        Assert.Equal("F.Cu", arc.Layer);
        Assert.Equal("2", arc.Net!.Id);
    }

    [Fact]
    public async Task Zones_are_parsed_with_outline_and_filled_polygons()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        KiCadPcbZone zone = Assert.Single(root!.Pcb[0].Routing.Zones);

        Assert.Equal("1", zone.Net!.Id);
        Assert.Equal("GND", zone.Net.Name);
        Assert.Contains("B.Cu", zone.Layers);

        Assert.Equal(4, Assert.Single(zone.OutlinePolygons).Points.Count);
        Assert.Equal(4, Assert.Single(zone.FilledPolygons).Points.Count);
    }

    [Fact]
    public async Task A_zone_with_no_polygons_is_dropped()
    {
        string content = """
        (kicad_pcb (version 20221018)
          (net 1 "GND")
          (zone (net 1) (net_name "GND") (layer "B.Cu"))
          (segment (start 0 0) (end 1 0) (width 0.25) (layer "F.Cu") (net 1))
        )
        """;

        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(content));

        Assert.Empty(root!.Pcb[0].Routing.Zones);
    }

    // -------------------------------------------------------------- highlight index

    [Fact]
    public async Task The_highlight_index_groups_routing_items_by_net()
    {
        // This index is what the overlay uses to light up a whole net at once.
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        var index = root!.Pcb[0].HighlightIndex;

        Assert.True(index.ContainsKey("1"));
        Assert.True(index.ContainsKey("2"));

        Assert.Equal(new[] { 0 }, index["1"].Segments);   // first segment is on net 1
        Assert.Equal(new[] { 1 }, index["2"].Segments);   // second segment is on net 2
        Assert.Equal(new[] { 0 }, index["1"].Vias);
        Assert.Equal(new[] { 0 }, index["2"].Arcs);
    }

    // ------------------------------------------------------------- s-expression edges

    [Fact]
    public async Task The_parser_ignores_semicolon_comments()
    {
        string content = """
        ; this whole line is a comment
        (kicad_pcb (version 20221018)
          (net 1 "GND")   ; trailing comment
          (segment (start 0 0) (end 1 0) (width 0.25) (layer "F.Cu") (net 1))
        )
        """;

        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(content));

        Assert.Single(root!.Pcb[0].Routing.Segments);
    }

    [Fact]
    public async Task The_parser_keeps_spaces_inside_quoted_strings()
    {
        string content = """
        (kicad_pcb (version 20221018)
          (net 1 "Net with spaces")
          (segment (start 0 0) (end 1 0) (width 0.25) (layer "F.Cu") (net 1))
        )
        """;

        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(content));

        Assert.Equal("Net with spaces", root!.Pcb[0].Nets.List.Single(n => n.Id == "1").Name);
    }

    [Fact]
    public async Task The_parser_unescapes_backslash_sequences_in_quoted_strings()
    {
        string content = """
        (kicad_pcb (version 20221018)
          (net 1 "Net \"quoted\" name")
          (segment (start 0 0) (end 1 0) (width 0.25) (layer "F.Cu") (net 1))
        )
        """;

        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(content));

        Assert.Equal("Net \"quoted\" name", root!.Pcb[0].Nets.List.Single(n => n.Id == "1").Name);
    }

    [Fact]
    public async Task Numbers_are_parsed_with_an_invariant_decimal_point()
    {
        // Guards against a Danish/German locale reading 0.25 as 25.
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        Assert.Equal(0.25, root!.Pcb[0].Routing.Segments[0].Width);
    }

    [Fact]
    public async Task Negative_coordinates_are_parsed()
    {
        string content = """
        (kicad_pcb (version 20221018)
          (net 1 "GND")
          (segment (start -10.5 -20.25) (end 0 0) (width 0.25) (layer "F.Cu") (net 1))
        )
        """;

        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(content));

        KiCadPoint2D start = root!.Pcb[0].Routing.Segments[0].Start!;

        Assert.Equal(-10.5, start.X);
        Assert.Equal(-20.25, start.Y);
    }

    [Fact]
    public async Task A_file_that_is_not_a_kicad_pcb_root_yields_no_pcb()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb("(something_else (version 1))"));
        Assert.Null(root);
    }

    [Fact]
    public async Task An_empty_file_yields_no_project()
    {
        Assert.Null(await this.LoadAsync(this.WritePcb("")));
    }

    // ------------------------------------------------------------------ schematics

    [Fact]
    public async Task A_schematic_file_is_loaded_and_reports_its_filename()
    {
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectRoot? root = await this.LoadAsync(sch);

        Assert.NotNull(root);
        KiCadSchematic schematic = Assert.Single(root!.Schematics);
        Assert.Equal("board.kicad_sch", schematic.Filename);
    }

    [Fact]
    public async Task Schematic_wires_are_parsed()
    {
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectRoot? root = await this.LoadAsync(sch);

        Assert.Equal(2, root!.Schematics[0].Wires.Count);
    }

    [Fact]
    public async Task Schematic_labels_are_split_by_scope()
    {
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectRoot? root = await this.LoadAsync(sch);
        KiCadSchematicLabels labels = root!.Schematics[0].Labels;

        Assert.Contains(labels.Local, l => l.Text == "CLK");
        Assert.Contains(labels.Global, l => l.Text == "GND");
    }

    [Fact]
    public async Task Pads_carry_the_pin_name_and_type_KiCad_copied_from_the_symbol()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(KiCadFixtures.PcbWithPinFunctions));

        List<KiCadPcbPad> pads = root!.Pcb[0].Footprints.Single().Pads;
        Assert.Equal(("~{RES}", "input"), (pads[0].PinFunction, pads[0].PinType));

        // An older pad, or one with nothing copied onto it, has neither.
        Assert.Null(pads[1].PinFunction);
        Assert.Null(pads[1].PinType);
    }

    // A footprint's name, value and datasheet - what a new board's components are made from - in
    // KiCad 7's properties and an older file's texts alike.
    [Fact]
    public async Task Footprints_carry_their_footprint_name_value_and_datasheet()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb(KiCadFixtures.PcbWithFootprintNames));

        List<KiCadPcbFootprint> footprints = root!.Pcb[0].Footprints;

        Assert.Equal(
            [
                ("U12", "Package_DIP:DIP-20_W7.62mm", "74LS373", "http://www.ti.com/lit/gpn/sn74LS373"),
                ("U22", "KU-14194HB-RevB-KiCad:DIP16", "4164-2", null),
            ],
            footprints.Select(footprint => (footprint.Reference, footprint.FootprintName, footprint.Value, footprint.Datasheet)));
    }

    // ###########################################################################################
    // A symbol's pins come from the sheet's own copy of its library symbol: every unit's (the gates
    // and the hidden power pins are one chip's), the De Morgan body style passed over, and a derived
    // symbol taking its parent's.
    // ###########################################################################################
    [Fact]
    public async Task Schematic_symbols_carry_every_pin_of_their_library_symbol()
    {
        string schematic = this.thisWorkspace.WriteFile("gates.kicad_sch", KiCadFixtures.SchematicWithLibrarySymbols);

        KiCadProjectRoot? root = await this.LoadAsync(schematic);

        List<KiCadSchematicSymbol> symbols = root!.Schematics[0].Symbols;
        Assert.Equal(3, symbols.Count);

        Assert.Equal(
            ["1:A:input", "3:~{Y}:output", "4:A:input", "14:VCC:power_in", "7:GND:power_in"],
            symbols[0].Pins.Select(pin => $"{pin.Number}:{pin.Name}:{pin.Type}"));
        Assert.Same(symbols[0].Pins, symbols[1].Pins);
        Assert.Equal(symbols[0].Pins, symbols[2].Pins);
    }

    [Fact]
    public async Task Schematic_symbols_expose_their_reference()
    {
        string sch = this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectRoot? root = await this.LoadAsync(sch);

        Assert.Contains(root!.Schematics[0].Symbols, s => s.Reference == "R1");
    }

    // ###########################################################################################
    // WHERE A SYMBOL LANDS ON ITS SHEET (owner decision, 2026-11-04) - what a component's rectangle is
    // drawn from. Turned, flipped, or both, "Test:L" covers another rectangle each time; see KiCadFixtures.
    // ###########################################################################################
    [Theory]
    [InlineData("L1", 98, 98, 104, 100)]
    [InlineData("L2", 98, 100, 104, 102)]
    [InlineData("L3", 96, 98, 102, 100)]
    [InlineData("L4", 98, 96, 100, 102)]
    [InlineData("L5", 98, 98, 100, 104)]
    public async Task A_symbols_extent_is_its_drawing_and_pins_turned_and_flipped_onto_the_sheet(string reference, double left, double top, double right, double bottom)
    {
        KiCadSheetExtent extent = (await this.PlacedSymbolsAsync()).First(symbol => symbol.Reference == reference).Extent!;

        Assert.Equal((left, top, right, bottom), (extent.Left, extent.Top, extent.Right, extent.Bottom));
    }

    // A unit draws its own part and the one common to all, in its own body style; a hidden pin draws
    // nothing, written either way; a derived symbol draws its parent's.
    [Fact]
    public async Task A_symbols_extent_is_of_its_own_unit_and_body_style()
    {
        List<KiCadSchematicSymbol> symbols = await this.PlacedSymbolsAsync();
        List<KiCadSchematicSymbol> u1 = symbols.Where(symbol => symbol.Reference == "U1").ToList();

        static (double, double, double, double) Of(KiCadSchematicSymbol symbol) =>
            (symbol.Extent!.Left, symbol.Extent.Top, symbol.Extent.Right, symbol.Extent.Bottom);

        Assert.Equal((200, 198, 203, 200), Of(u1[0]));
        Assert.Equal((200, 198, 212, 200), Of(u1[1]));
        Assert.Equal((200, 194, 207, 200), Of(symbols.First(symbol => symbol.Reference == "U2")));
        Assert.Equal((200, 194, 207, 200), Of(symbols.First(symbol => symbol.Reference == "U3")));
        Assert.Equal((200, 198, 212, 200), Of(symbols.First(symbol => symbol.Reference == "U4")));
    }

    [Fact]
    public async Task A_symbol_with_no_copy_in_the_sheets_library_has_no_extent()
    {
        Assert.Null((await this.PlacedSymbolsAsync()).First(symbol => symbol.Reference == "U5").Extent);
    }

    private async Task<List<KiCadSchematicSymbol>> PlacedSymbolsAsync()
    {
        string schematic = this.thisWorkspace.WriteFile("placed.kicad_sch", KiCadFixtures.SchematicWithPlacedSymbols);

        return (await this.LoadAsync(schematic))!.Schematics[0].Symbols;
    }

    // ###########################################################################################
    // *** A POWER SYMBOL NAMES THE NET AT ITS PIN'S TIP (owner decision, 2026-11-04). *** By its Value, and
    // by its pin's name too where that differs (250469's "9V_UNREG" has a pin "+9V_UNREG", what its PCB calls
    // the net). A pin named "~" or nothing is no name. PWR_FLAG is flagged as power, but its pin drives, and
    // read as a label it would make a net of "PWR_FLAG". A symbol not flagged as power is no rail.
    // ###########################################################################################
    [Fact]
    public async Task A_power_symbol_is_a_label_at_its_pins_tip_and_a_flag_is_none()
    {
        string schematic = this.thisWorkspace.WriteFile("power.kicad_sch", KiCadFixtures.SchematicWithPowerSymbols);

        KiCadSchematicLabels labels = (await this.LoadAsync(schematic))!.Schematics[0].Labels;

        Assert.Equal(
            [("+5V", 10.0, 10.0), ("GND", 20.0, 10.0), ("9V_UNREG", 35.0, 10.0), ("+9V_UNREG", 35.0, 10.0), ("VEE", 42.54, 10.0)],
            labels.Power.Select(label => (label.Text!, label.At!.X, Math.Round(label.At.Y, 6))));

        Assert.Equal(42.54, labels.Power.Single(label => label.Text == "VEE").At!.X, 6);
        Assert.Empty(labels.Local);
        Assert.Empty(labels.Global);
    }

    // What a sheet of power symbols was missing (owner report, 2026-11-04: the Open128's "Power" sheet had
    // 221 wires and no net CRT could find): the rails reach their wires, and whatever joins them end to end.
    [Fact]
    public async Task A_wire_at_a_power_symbol_is_on_its_net()
    {
        string schematic = this.thisWorkspace.WriteFile("power.kicad_sch", KiCadFixtures.SchematicWithPowerSymbols);

        KiCadProjectBundle? bundle = await KiCadProjectLoader.LoadRawAsync([schematic]);

        Dictionary<string, List<KiCadResolvedPath>> nets = bundle!.SchematicNetPathIndexBySchematicIndex[0];

        Assert.Equal(2, nets["+5V"].Count);
        Assert.Single(nets["GND"]);
        Assert.False(nets.ContainsKey("PWR_FLAG"));
        Assert.Equal(["+5V", "GND"], nets.Keys.Order());
    }

    // ###########################################################################################
    // A NET'S WIRES ONCE EACH, HOWEVER MANY LABELS NAME IT (code review, 2026-12-07, Security): every label flooded the
    // whole run of wires it touches and copied each of them again, so a sheet's hundred GND symbols on one run of
    // a thousand wires held a hundred thousand copies - and a KiCad file is anybody's once it is published. Three labels
    // on a run of four wires, and a star of wires all meeting at one point, are each wire once.
    // ###########################################################################################
    [Fact]
    public async Task A_net_named_by_several_labels_holds_each_of_its_wires_once()
    {
        const string Sheet = """
            (kicad_sch (version 20230121) (generator eeschema)
              (wire (pts (xy 0 0) (xy 10 0)))
              (wire (pts (xy 10 0) (xy 20 0)))
              (wire (pts (xy 20 0) (xy 30 0)))
              (wire (pts (xy 30 0) (xy 40 0)))
              (wire (pts (xy 100 100) (xy 110 100)))
              (wire (pts (xy 100 100) (xy 100 110)))
              (wire (pts (xy 100 100) (xy 90 100)))
              (label "GND" (at 5 0 0))
              (label "GND" (at 25 0 0))
              (label "GND" (at 40 0 0))
              (label "STAR" (at 110 100 0))
              (label "STAR" (at 100 110 0))
            )
            """;

        string schematic = this.thisWorkspace.WriteFile("labels.kicad_sch", Sheet);

        KiCadProjectBundle? bundle = await KiCadProjectLoader.LoadRawAsync([schematic]);
        Dictionary<string, List<KiCadResolvedPath>> nets = bundle!.SchematicNetPathIndexBySchematicIndex[0];

        Assert.Equal(4, nets["GND"].Count);
        Assert.Equal(3, nets["STAR"].Count);
    }

    // ----------------------------------------------------------------------- views

    [Fact]
    public async Task A_view_is_built_for_each_source_file()
    {
        this.thisWorkspace.WriteFile("board.kicad_sch", KiCadFixtures.Schematic);
        string pcb = this.WritePcb();
        string sch = Path.Combine(this.thisWorkspace.Root, "board.kicad_sch");

        KiCadProjectRoot? root = await this.LoadAsync(pcb, sch);

        Assert.NotEmpty(root!.Project.Views);
        Assert.Contains(root.Project.Views, v => v.SourceKind.Equals("pcb", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(root.Project.Views, v => v.SourceKind.Equals("schematic", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task Pcb_views_point_back_at_their_pcb_by_index()
    {
        KiCadProjectRoot? root = await this.LoadAsync(this.WritePcb());

        foreach (KiCadProjectView view in root!.Project.Views
                     .Where(v => v.SourceKind.Equals("pcb", StringComparison.OrdinalIgnoreCase)))
        {
            Assert.InRange(view.SourceIndex, 0, root.Pcb.Count - 1);
        }
    }

    // ------------------------------------------------------------------ child sheet PINS

    // ###########################################################################################
    // *** SHEET PINS ARE WHAT MAKE A CROSS-SHEET NET FOLLOWABLE (owner report, 2026-09-24). ***
    //
    // A hierarchical design renames a net at every boundary: the C128 userport sheet draws "CNT1"
    // while the PCB calls that copper "/I{slash}O/Serial Bus/CNT", because on the parent sheet the
    // two child sheets are wired together through pins of those two names. Selecting CN9 therefore
    // highlighted every trace except those two.
    //
    // The parser used to read a (sheet ...) node for its Sheetname/Sheetfile only and throw the
    // pins away, so the information needed to connect them did not survive the load at all.
    // KiCadSheetNetAliases consumes what these tests pin down.
    // ###########################################################################################
    [Fact]
    public async Task A_child_sheet_carries_its_boundary_PINS()
    {
        string parent = this.thisWorkspace.WriteFile(
            "root.kicad_sch", KiCadFixtures.SchematicParentJoiningTwoChildren);
        string userport = this.thisWorkspace.WriteFile(
            "userport.kicad_sch", KiCadFixtures.SchematicUserportChild);
        string serialBus = this.thisWorkspace.WriteFile(
            "serialbus.kicad_sch", KiCadFixtures.SchematicSerialBusChild);

        KiCadProjectRoot? root = await this.LoadAsync(parent, userport, serialBus);

        KiCadSchematic parentSheet = root!.Schematics
            .Single(schematic => schematic.Filename == "root.kicad_sch");

        Assert.Equal(2, parentSheet.ChildSheets.Count);

        KiCadSchematicChildSheet userportChild = parentSheet.ChildSheets
            .Single(child => child.SheetName == "Userport");

        KiCadSchematicSheetPin pin = Assert.Single(userportChild.Pins);

        Assert.Equal("CNT1", pin.Name);
        Assert.Equal("CNT1", pin.NormalizedName);

        // The POSITION is what ties the pin to the parent's wire, so it has to survive too.
        Assert.NotNull(pin.At);
        Assert.Equal(10, pin.At!.X);
        Assert.Equal(10, pin.At.Y);
    }

    [Fact]
    public async Task A_child_sheet_pin_records_the_file_it_belongs_to()
    {
        // The alias builder resolves a pin to a loaded schematic through this file name, so a
        // missing one silently disables the whole feature for that sheet.
        string parent = this.thisWorkspace.WriteFile(
            "root.kicad_sch", KiCadFixtures.SchematicParentJoiningTwoChildren);
        string userport = this.thisWorkspace.WriteFile(
            "userport.kicad_sch", KiCadFixtures.SchematicUserportChild);
        string serialBus = this.thisWorkspace.WriteFile(
            "serialbus.kicad_sch", KiCadFixtures.SchematicSerialBusChild);

        KiCadProjectRoot? root = await this.LoadAsync(parent, userport, serialBus);

        KiCadSchematic parentSheet = root!.Schematics
            .Single(schematic => schematic.Filename == "root.kicad_sch");

        Assert.Equal(
            new[] { "serialbus.kicad_sch", "userport.kicad_sch" },
            parentSheet.ChildSheets
                .Select(child => child.FileName)
                .OrderBy(name => name, StringComparer.Ordinal)
                .ToArray());
    }

    [Fact]
    public async Task A_sheet_with_no_child_sheets_reports_none()
    {
        // A flat design must produce an empty list rather than null - single-sheet boards were
        // unaffected by the cross-sheet bug and must stay unaffected by its fix.
        string flat = this.thisWorkspace.WriteFile("flat.kicad_sch", KiCadFixtures.Schematic);

        KiCadProjectRoot? root = await this.LoadAsync(flat);

        Assert.Empty(root!.Schematics.Single().ChildSheets);
    }

    // ###########################################################################################
    // END TO END, through the real loader: the userport sheet resolves the SERIAL BUS name for the
    // wire it calls CNT1. This is the reported bug reduced to its smallest reproduction, and it
    // fails against the version with no alias table.
    // ###########################################################################################
    [Fact]
    public async Task A_sheet_resolves_the_OTHER_sheets_name_for_a_wire_they_share()
    {
        string parent = this.thisWorkspace.WriteFile(
            "root.kicad_sch", KiCadFixtures.SchematicParentJoiningTwoChildren);
        string userport = this.thisWorkspace.WriteFile(
            "userport.kicad_sch", KiCadFixtures.SchematicUserportChild);
        string serialBus = this.thisWorkspace.WriteFile(
            "serialbus.kicad_sch", KiCadFixtures.SchematicSerialBusChild);

        KiCadProjectBundle? bundle = await KiCadProjectLoader.LoadRawAsync(
            [parent, userport, serialBus]);

        Assert.NotNull(bundle);

        int userportIndex = bundle!.Root.Schematics
            .Select((schematic, index) => (schematic, index))
            .Single(pair => pair.schematic.Filename == "userport.kicad_sch")
            .index;

        var index = bundle.SchematicNetPathIndexBySchematicIndex[userportIndex];

        // Its own name still resolves...
        Assert.True(index.ContainsKey("CNT1"));

        // ...and now so does the name the PCB actually carries for that copper.
        Assert.True(index.ContainsKey("CNT"));

        // The SAME geometry, not a second copy of it: an alias is another way to ask for one net.
        Assert.Same(index["CNT1"], index["CNT"]);
    }
}
