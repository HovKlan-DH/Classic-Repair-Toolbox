using Avalonia;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;

namespace CRT.Mobile.Tests.KiCad;

// Which of a board's files are its KiCad data, what views they make, and which a picture shows -
// the desktop CRT's rules (KiCadRawProjectLoader, KiCadRawFileScanner, the Schematics tab).
public sealed class KiCadProjectTests : IDisposable
{
    private readonly TempFolder folder = new();

    public void Dispose() => this.folder.Dispose();

    [Fact]
    public void Only_the_kinds_of_file_read_under_KiCad_data_are_read_in_order_of_their_names()
    {
        var board = new BoardFile();
        board.Files.AddRange(new[]
        {
            "KiCad data/Pages/child.kicad_sch",
            "KiCad data/main.kicad_sch",
            "KiCad data/board.kicad_pro",
            "KiCad data/board.kicad_pcb",
            "KiCad data/board-backups/old.kicad_sch",
            "KiCad data/.git/x.kicad_sch",
            "KiCad data/._board.kicad_pcb",
            "KiCad data/fp-info-cache/y.kicad_pcb",
            "KiCad data/KiCad-traces.json",
            "Board layout.png",
            "Other/z.kicad_pcb",
        }.Select(name => new StoredFileRow { Name = name }));

        Assert.Equal(
            ["KiCad data/board.kicad_pcb", "KiCad data/main.kicad_sch", "KiCad data/Pages/child.kicad_sch"],
            KiCadProject.FilesOf(board));
    }

    // A project file's sheet is read right after it, before files whose names sort between the
    // two; without a project file of its stem, a sheet is read in its name's turn.
    [Fact]
    public void A_project_files_sheet_is_read_right_after_it()
    {
        var board = new BoardFile();
        board.Files.AddRange(new[]
        {
            "KiCad data/b.kicad_pro",
            "KiCad data/b.kicad_sch",
            "KiCad data/b.kicad_pro.old.kicad_sch",
            "KiCad data/c.kicad_pcb",
            "KiCad data/c.kicad_q.kicad_sch",
            "KiCad data/c.kicad_sch",
        }.Select(name => new StoredFileRow { Name = name }));

        Assert.Equal(
            [
                "KiCad data/b.kicad_sch", "KiCad data/b.kicad_pro.old.kicad_sch",
                "KiCad data/c.kicad_pcb", "KiCad data/c.kicad_q.kicad_sch", "KiCad data/c.kicad_sch",
            ],
            KiCadProject.FilesOf(board));
    }

    // A file that cannot be read - gone, or nested past the limit - is left out, the rest read.
    [Fact]
    public void A_file_that_cannot_be_read_is_left_out_and_the_rest_are_read()
    {
        string deep = Path.Combine(this.folder.Path, "deep.kicad_sch");
        File.WriteAllText(deep, new string('(', SExpression.MaximumDepth + 1) + "kicad_sch" + new string(')', SExpression.MaximumDepth + 1));

        List<(string Name, string Path)> files = KiCadFixtures.WriteProject(this.folder.Path);
        files.Insert(0, ("KiCad data/gone.kicad_pcb", Path.Combine(this.folder.Path, "gone.kicad_pcb")));
        files.Add(("KiCad data/deep.kicad_sch", deep));

        Assert.Equal(
            ["board - PCB Top", "board - PCB Bottom", "main", "Child sheet"],
            KiCadProject.Load(files).Views.Select(v => v.DisplayName));
    }

    // Cancelled, the loading stops before its first file - even one with nothing in it to read.
    [Fact]
    public void A_load_cancelled_stops_before_its_first_file()
    {
        string empty = Path.Combine(this.folder.Path, "empty.kicad_pcb");
        File.WriteAllText(empty, string.Empty);

        Assert.Throws<OperationCanceledException>(() => KiCadProject.Load([("KiCad data/empty.kicad_pcb", empty)], new CancellationToken(canceled: true)));
    }

    // A child named before its parent is still read after it, by the name the parent gives it;
    // sheets that are only each other's children are read too, from the first by name.
    [Fact]
    public void Sheets_are_read_parent_first_and_sheets_only_each_others_children_too()
    {
        List<(string Name, string Path)> files = this.Write(
            ("KiCad data/a_child.kicad_sch", KiCadProjectTests.SheetNaming(null, null)),
            ("KiCad data/main.kicad_sch", KiCadProjectTests.SheetNaming("Child sheet", "a_child.kicad_sch")),
            ("KiCad data/x.kicad_sch", KiCadProjectTests.SheetNaming("Y sheet", "y.kicad_sch")),
            ("KiCad data/y.kicad_sch", KiCadProjectTests.SheetNaming("X sheet", "x.kicad_sch")));

        Assert.Equal(["main", "Child sheet", "x", "Y sheet"], KiCadProject.Load(files).Views.Select(v => v.DisplayName));
    }

    // A picture without a name shows no view, whatever its cadName; a project of sheets alone
    // has no board sides, and its components no nets.
    [Fact]
    public void A_picture_without_a_name_or_a_project_without_a_pcb_shows_no_board_view()
    {
        Assert.Null(KiCadFixtures.LoadProject(this.folder.Path).ViewFor(" ", "main"));

        KiCadProject sheets = KiCadProject.Load(this.Write(("KiCad data/main.kicad_sch", KiCadProjectTests.SheetNaming(null, null))));

        Assert.Equal("main", Assert.Single(sheets.Views).DisplayName);
        Assert.Null(sheets.ViewFor("Top (replica)", null));
        Assert.Null(sheets.ViewFor("Bottom (replica)", null));
        Assert.Empty(sheets.NetsOf(new HashSet<string>(["U1"])));
    }

    // A board's bottom side shows its bottom copper over its top's; the top the other way round.
    [Fact]
    public void A_sides_copper_is_its_own_layer_over_the_other()
    {
        Assert.Equal(("F.Cu", "B.Cu"), (new KiCadView(ViewKind.PcbTop, "", 0).Layer, new KiCadView(ViewKind.PcbTop, "", 0).OtherLayer));
        Assert.Equal(("B.Cu", "F.Cu"), (new KiCadView(ViewKind.PcbBottom, "", 0).Layer, new KiCadView(ViewKind.PcbBottom, "", 0).OtherLayer));
    }

    // A PCB is two views; a root sheet is named by its file, a child by its parent's name for it.
    [Fact]
    public void A_pcb_is_its_two_sides_and_a_child_sheet_takes_the_name_its_parent_gives_it()
    {
        KiCadProject project = KiCadFixtures.LoadProject(this.folder.Path);

        Assert.Equal(
            ["board - PCB Top", "board - PCB Bottom", "main", "Child sheet"],
            project.Views.Select(v => v.DisplayName));
        Assert.Equal([ViewKind.PcbTop, ViewKind.PcbBottom, ViewKind.Sheet, ViewKind.Sheet], project.Views.Select(v => v.Kind));
    }

    [Theory]
    [InlineData("Anything", "board - PCB Bottom", "board - PCB Bottom")]
    [InlineData("main", "", "main")]
    [InlineData("Top (replica)", "", "board - PCB Top")]
    [InlineData("Bottom (replica)", " ", "board - PCB Bottom")]
    [InlineData("Schematics #2 of 2", "", "Child sheet")]
    [InlineData("Child Sheet", "", "Child sheet")]
    public void A_picture_shows_the_view_its_cad_name_or_its_own_name_says(string schematicName, string cadName, string view)
    {
        KiCadProject project = KiCadFixtures.LoadProject(this.folder.Path);

        Assert.Equal(view, project.ViewFor(schematicName, cadName)?.DisplayName);
    }

    [Theory]
    [InlineData("Board layout", "")]
    [InlineData("Schematics #3 of 3", "")]
    [InlineData("Top (replica)", "Not a view")]
    public void A_picture_naming_no_view_shows_none(string schematicName, string cadName)
    {
        Assert.Null(KiCadFixtures.LoadProject(this.folder.Path).ViewFor(schematicName, cadName));
    }

    // *** A "BOARD LAYOUT" PICTURE FETCHED THE BOARD'S 45-MB PCB FILE (2026-12-11). *** Whether a
    // picture may show a view is told from the board's lists, before anything is fetched.
    [Theory]
    [InlineData("Board layout", "", false, false)]
    [InlineData("Board layout", "", true, true)]
    [InlineData("Anything", "board - PCB Bottom", false, true)]
    [InlineData("board - PCB Top", "", false, true)]
    [InlineData("board - PCB Bottom", "", false, true)]
    [InlineData("main", "", false, true)]
    [InlineData("Top (replica)", "", false, true)]
    [InlineData("Schematics #2 of 2", "", false, true)]
    public void A_picture_may_show_a_view_by_its_cad_name_its_calibration_or_a_name_the_files_make(string schematicName, string cadName, bool calibrated, bool mayShow)
    {
        var board = new BoardFile();
        board.Files.AddRange(new[] { "KiCad data/board.kicad_pcb", "KiCad data/main.kicad_sch", "KiCad data/Pages/child.kicad_sch", "Board layout.png" }.Select(name => new StoredFileRow { Name = name }));

        if (calibrated)
            board.KiCadCalibrations.Add(new KiCadCalibrationRow { Schematic = $" {schematicName.ToUpperInvariant()} " });

        var schematic = new SchematicRow { Name = schematicName, CadName = cadName };

        Assert.Equal(mayShow, KiCadProject.MayShowView(board, schematic, KiCadProject.FilesOf(board)));
        Assert.False(KiCadProject.MayShowView(board, schematic, []));
    }

    [Theory]
    [InlineData("KiCad data/main.kicad_sch", "Pages/child.kicad_sch", "KiCad data/Pages/child.kicad_sch")]
    [InlineData("KiCad data/Pages/child.kicad_sch", "../main.kicad_sch", "KiCad data/main.kicad_sch")]
    [InlineData("KiCad data/main.kicad_sch", "pages\\CHILD.kicad_sch", "KiCad data/Pages/child.kicad_sch")]
    [InlineData("KiCad data/main.kicad_sch", "../../../etc/passwd", null)]
    [InlineData("KiCad data/main.kicad_sch", "//server/share/x.kicad_sch", null)]
    [InlineData("KiCad data/main.kicad_sch", "", null)]
    [InlineData("KiCad data/main.kicad_sch", "./Pages//child.kicad_sch", "KiCad data/Pages/child.kicad_sch")]
    public void A_child_sheet_is_followed_only_to_another_of_the_boards_sheets(string parent, string sheetFile, string? child)
    {
        var roots = new Dictionary<string, SNode>(StringComparer.OrdinalIgnoreCase)
        {
            ["KiCad data/main.kicad_sch"] = new SNode(),
            ["KiCad data/Pages/child.kicad_sch"] = new SNode(),
        };

        Assert.Equal(child, KiCadProject.ChildOf(parent, sheetFile, roots));
    }

    // A label names its wire's whole run; a power symbol is a label.
    [Fact]
    public void A_label_names_every_wire_its_wire_joins_end_to_end()
    {
        KiCadProject project = KiCadFixtures.LoadProject(this.folder.Path);
        Dictionary<string, List<IReadOnlyList<Point>>> main = project.SheetNetIndex[0];

        Assert.Equal(2, main["A0"].Count);
        Assert.Equal(new Point(50, 50), main["gnd"].Single()[0]);
        Assert.False(main.ContainsKey("CNT1"));
    }

    // The child's CNT1 pin meets the parent's CNT label on one wire: on the child, CNT is CNT1.
    [Fact]
    public void A_net_renamed_at_a_sheet_boundary_answers_to_its_other_name_on_the_child()
    {
        KiCadProject project = KiCadFixtures.LoadProject(this.folder.Path);
        Dictionary<string, List<IReadOnlyList<Point>>> child = project.SheetNetIndex[1];

        Assert.Same(child["CNT1"], child["CNT"]);
        Assert.Equal(new Point(30, 30), child["CNT"].Single()[0]);
    }

    [Fact]
    public void A_components_nets_are_its_pads_nets()
    {
        KiCadProject project = KiCadFixtures.LoadProject(this.folder.Path);

        Assert.Equal(
            ["A0", "~{RESET}"],
            project.NetsOf(new HashSet<string>(["u1"], StringComparer.OrdinalIgnoreCase)).Order(StringComparer.Ordinal));
    }

    [Theory]
    [InlineData("Schematics #1 of 2", 1)]
    [InlineData("Page #12 of 20", 12)]
    [InlineData("#1 of 2", 1)]
    [InlineData("Schematics 1 of 2", null)]
    [InlineData("#0 of 2", null)]
    public void A_pages_number_is_read_from_its_name(string name, int? page)
    {
        Assert.Equal(page, KiCadProject.PageOrdinalOf(name));
    }

    // "#n of m" is a sheet: a board with a PCB and no sheet has none to show.
    [Fact]
    public void A_page_number_may_show_a_view_only_with_a_sheet_among_the_files()
    {
        var board = new BoardFile();
        var schematic = new SchematicRow { Name = "Schematics #1 of 1" };

        Assert.False(KiCadProject.MayShowView(board, schematic, ["KiCad data/board.kicad_pcb"]));
        Assert.True(KiCadProject.MayShowView(board, schematic, ["KiCad data/main.kicad_sch"]));
    }

    // A sheet with one child sheet, or none when `childName` is null.
    private static string SheetNaming(string? childName, string? childFile) => childName is null
        ? "(kicad_sch (version 20230121) (generator eeschema))"
        : $"""
            (kicad_sch (version 20230121) (generator eeschema)
              (sheet (at 200 200) (size 20 20)
                (property "Sheetname" "{childName}")
                (property "Sheetfile" "{childFile}")))
            """;

    // The files written into the test's folder, each with where it is.
    private List<(string Name, string Path)> Write(params (string Name, string Text)[] files) =>
        files.Select(file =>
        {
            string path = Path.Combine(this.folder.Path, file.Name.Replace('/', '_'));
            File.WriteAllText(path, file.Text);
            return (file.Name, path);
        }).ToList();
}
