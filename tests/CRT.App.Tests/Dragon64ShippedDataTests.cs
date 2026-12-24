using System.Collections.Concurrent;
using System.Text;
using Handlers.DataHandling;
using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON 64 AS IT SHIPS (2026-12-24) - Assets/Data's "Dragon Data/Dragon 64", Issue 5 and Issue 6, made from Ciaran Anscomb's
// KiCad project (Issue 5's version of it Julian Brown's) by CRT's own classes (KiCadComponentTable, DatasheetPins,
// KiCadFootprintMarks, BoardDocumentMapping). Every test here runs on BOTH boards; what differs is said by the two classes at the end.
//
// The board is data, so what can go wrong is data: a file missing from the store, a mark beside its component, a pin-out one pin
// out. The strongest check here is the netlist's: a chip's supply, ground, address and data pins, as CRT's datasheet pin-outs name
// them, are where the REAL board wires those very nets - two sources that know nothing of each other.
//
// No oscilloscope baselines yet: they need a working board, and come later through the "Contribute" tab.
// ###########################################################################################
public abstract class Dragon64ShippedDataTests : IDisposable
{
    // The boards read once for the run, by name.
    private static readonly ConcurrentDictionary<string, Lazy<BoardDocument>> Documents = new();
    private static readonly ConcurrentDictionary<string, Lazy<BoardContent>> Contents = new();

    private readonly string thisBoardName;
    private readonly int thisComponents;

    protected Dragon64ShippedDataTests(string boardName, int components)
    {
        this.thisBoardName = boardName;
        this.thisComponents = components;
    }

    private string BoardId => IdOf(this.thisBoardName);

    private BoardDocument Document => DocumentOf(this.thisBoardName);

    private protected BoardContent Content => ContentOf(this.thisBoardName);

    private static readonly Lazy<string> DataRoot = new(FindDataRoot);

    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose()
    {
        this.thisWorkspace.Dispose();
        GC.SuppressFinalize(this);
    }

    private static string IdOf(string boardName) => "Dragon Data/Dragon 64/" + boardName;

    private static BoardDocument DocumentOf(string boardName) =>
        Documents.GetOrAdd(boardName, name => new(() => DataTreeJson.ReadBoard(File.ReadAllText(BoardFile(IdOf(name)), Encoding.UTF8)))).Value;

    private protected static BoardContent ContentOf(string boardName) =>
        Contents.GetOrAdd(boardName, name => new(() => BoardDocumentMapping.ToContent(DocumentOf(name)))).Value;

    private static string FindDataRoot()
    {
        for (DirectoryInfo? folder = new(AppContext.BaseDirectory); folder is not null; folder = folder.Parent)
        {
            string data = Path.Combine(folder.FullName, "Assets", "Data");

            if (File.Exists(Path.Combine(folder.FullName, "Classic-Repair-Toolbox.slnx")) && Directory.Exists(data))
            {
                return data;
            }
        }

        throw new DirectoryNotFoundException("Assets/Data was not found above the test's folder.");
    }

    private static string BoardFile(string boardId) => Path.Combine([DataRoot.Value, .. DataTreeLayout.BoardFilePath(boardId).Split('/')]);

    private static string StoredPath(BoardDocument.StoredFileRow file) =>
        Path.Combine([DataRoot.Value, .. DataTreeLayout.StoredFilePath(file.Sha256, file.Name).Split('/', '\\')]);

    // The board's KiCad project, its files put back under their own names - the sheets name each other.
    private protected async Task<KiCadProjectRoot> ProjectAsync()
    {
        const string prefix = "KiCad data/";
        var paths = new List<string>();

        foreach (BoardDocument.StoredFileRow file in this.Document.Files.Where(file => file.Name.StartsWith(prefix, StringComparison.Ordinal)))
        {
            string path = Path.Combine(this.thisWorkspace.Root, file.Name[prefix.Length..]);
            File.Copy(StoredPath(file), path);
            paths.Add(path);
        }

        KiCadProjectBundle? bundle = await KiCadProjectLoader.LoadRawAsync(paths);

        return Assert.IsType<KiCadProjectRoot>(bundle?.Root);
    }

    private protected static string NetOf(KiCadProjectRoot root, string label, string pin) =>
        root.Pcb[0].Footprints.Single(footprint => footprint.Reference == label)
            .Pads.First(pad => pad.Number == pin).Net?.Name ?? string.Empty;

    private IEnumerable<ComponentEntry> Chips() => this.Content.Board.Components.Where(row => row.Category == "IC");

    [Fact]
    public void The_main_file_lists_the_board_once()
    {
        MainDocument main = DataTreeJson.ReadMain(File.ReadAllText(Path.Combine(DataRoot.Value, "Classic-Repair-Toolbox.v4.0.0.json"), Encoding.UTF8));
        MainDocument.BoardListingRow row = Assert.Single(main.Boards, board => board.BoardId == this.BoardId);

        Assert.Equal("Dragon 64", row.HardwareName);
        Assert.Equal(this.thisBoardName, row.BoardName);
        Assert.Equal(row.HardwareName, this.Document.HardwareName);
        Assert.Equal(row.BoardName, this.Document.BoardName);
    }

    // A layout of its own would "change" the file the first time CRT or the server wrote it.
    [Fact]
    public void The_board_file_is_written_as_CRT_writes_it()
    {
        Assert.Equal(DataTreeJson.Write(this.Document), File.ReadAllText(BoardFile(this.BoardId), Encoding.UTF8));
    }

    [Fact]
    public void Every_file_the_board_lists_is_in_the_store_with_its_own_bytes()
    {
        Assert.NotEmpty(this.Document.Files);

        foreach (BoardDocument.StoredFileRow file in this.Document.Files)
        {
            string path = StoredPath(file);

            Assert.True(File.Exists(path), $"{file.Name} is not in the store");
            Assert.Equal(file.Size, new FileInfo(path).Length);
            Assert.Equal(file.Sha256, DataTreeLayout.Sha256Of(path));
        }
    }

    // The very checks the "Contribute" tab, Submit and the server make - with no board published, so every credit is judged too.
    [Fact]
    public void CRTs_own_checks_find_nothing_to_say()
    {
        IReadOnlyList<BoardDataProblem> problems = BoardDataChecks.Check(
            BoardCheckRows.From(this.Content.Board, null),
            new DiskFileLookup(DataRoot.Value, string.Empty, DataTreeLayout.BoardFilePath(this.BoardId)),
            BoardCheckScope.Everything);

        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems.Select(problem => problem.Message)));
    }

    [Fact]
    public async Task CRT_reads_the_KiCad_project_whole()
    {
        KiCadProjectRoot root = await this.ProjectAsync();

        Assert.Equal(5, root.Schematics.Count);
        Assert.Equal(["Bottom", "Sheet", "Sheet", "Sheet", "Sheet", "Sheet", "Top"], root.Project.Views.Select(view => BoardKiCadFacts.SideOf(view).ToString()).Order());

        // Its components and the 5 mounting holes.
        Assert.Equal(this.thisComponents, this.Content.Board.Components.Count);
        Assert.Equal(this.thisComponents + 5, root.Pcb[0].Footprints.Count);
        Assert.Equal(
            KiCadComponentTable.Of(root).Select(component => component.Label).Order(StringComparer.Ordinal),
            this.Content.Board.Components.Select(row => row.BoardLabel).Order(StringComparer.Ordinal));
    }

    // Marked by KiCad's own places under each image's alignment: a mark moved, or an alignment changed without them, fails here.
    [Fact]
    public async Task Every_component_is_marked_where_KiCad_has_it_on_every_image()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        BoardData board = this.Content.Board;
        var unmarked = new BoardData { Schematics = board.Schematics, Components = board.Components };

        Assert.Equal(7, board.Schematics.Count);

        foreach (BoardSchematicEntry picture in board.Schematics)
        {
            BoardDocument.StoredFileRow file = this.Document.Files.Single(row => row.Name == picture.SchematicImageFile);
            KiCadMarkPlan plan = KiCadFootprintMarks.Plan(
                new BoardContent(unmarked, this.Content.Calibrations, []), picture.SchematicName, root, ImagePixelSize.TryRead(StoredPath(file)));

            Assert.Null(plan.Problem);

            static string Said(ComponentHighlightEntry mark) => $"{mark.BoardLabel} {mark.X},{mark.Y} {mark.Width}x{mark.Height}";

            Assert.Equal(
                plan.Marks(unmarked).Select(Said).Order(StringComparer.Ordinal),
                board.ComponentHighlights.Where(mark => mark.SchematicName == picture.SchematicName).Select(Said).Order(StringComparer.Ordinal));
        }

        Assert.Equal(board.Components.Count, board.ComponentHighlights.Where(mark => mark.SchematicName == board.Schematics[0].SchematicName).Select(mark => mark.BoardLabel).Distinct().Count());
    }

    // The LM1889N is listed with its bare pins and nothing more, as on the ZX Spectrum's board (project decision, 2026-12-24).
    [Fact]
    public void Every_chip_but_the_LM1889N_has_its_datasheets_pins()
    {
        ILookup<string, ComponentPinEntry> pins = this.Content.Board.ComponentPins.ToLookup(pin => pin.BoardLabel);

        Assert.Equal(40, this.Chips().Count());

        foreach (ComponentEntry chip in this.Chips())
        {
            DatasheetPinout? datasheet = DatasheetPins.PinoutOf(chip, pins[chip.BoardLabel].ToList());

            if (chip.TechnicalNameOrValue == "LM1889N")
            {
                Assert.Null(datasheet);
                Assert.Equal(18, pins[chip.BoardLabel].Count());
                Assert.All(pins[chip.BoardLabel], pin => Assert.Equal(string.Empty, pin.Name + pin.Direction));
                continue;
            }

            Assert.True(datasheet is not null, $"{chip.BoardLabel} ({chip.TechnicalNameOrValue}) has no datasheet pin-out");
            Assert.Equal(
                datasheet.Pins.Select(pin => (pin.Pin, pin.Name, pin.Direction)),
                pins[chip.BoardLabel].Select(pin => (pin.Pin, pin.Name, pin.Direction)));
        }
    }

    // *** THE BOARD'S WIRING AGAINST THE DATASHEETS. *** A ground pin on GND and a supply pin on a supply, for every chip.
    [Fact]
    public async Task Every_chips_ground_and_supply_pins_are_on_ground_and_a_supply_of_the_real_board()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        string[] supplies = ["+5V", "+12V", "-12V", "-5V"];
        int looked = 0;

        foreach (ComponentPinEntry pin in this.Content.Board.ComponentPins.Where(pin => this.Chips().Any(chip => chip.BoardLabel == pin.BoardLabel)))
        {
            string net = NetOf(root, pin.BoardLabel, pin.Pin);

            if (pin.Direction == "Ground")
            {
                Assert.True(net == "GND", $"{pin.BoardLabel} pin {pin.Pin} ({pin.Name}) is on {net}");
                looked++;
            }
            else if (pin.Direction == "Power")
            {
                // The 4053 switches signals no lower than ground here, so its negative supply is tied to it.
                bool fits = supplies.Contains(net) || (pin.Name == "VEE" && net == "GND");
                Assert.True(fits, $"{pin.BoardLabel} pin {pin.Pin} ({pin.Name}) is on {net}");
                looked++;
            }
        }

        Assert.True(looked >= 78, $"only {looked} pins looked at");
    }

    // The buses: A0 of the CPU, the SAM and the ROMs on /A0, D0 (a ROM's O0) on /D0, and so on.
    [Theory]
    [InlineData("IC38", 24)]
    [InlineData("IC39", 16)]
    [InlineData("IC5", 8)]
    [InlineData("IC8", 8)]
    [InlineData("IC11", 8)]
    [InlineData("IC34", 22)]
    [InlineData("IC37", 22)]
    public async Task A_chips_address_and_data_pins_are_on_those_very_lines_of_the_real_board(string label, int lines)
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        var bus = this.Content.Board.ComponentPins
            .Where(pin => pin.BoardLabel == label && System.Text.RegularExpressions.Regex.IsMatch(pin.Name, @"^[ADO]\d+$"))
            .ToList();

        Assert.Equal(lines, bus.Count);
        Assert.All(bus, pin => Assert.Equal("/" + pin.Name.Replace('O', 'D'), NetOf(root, label, pin.Pin)));
    }

    // The clocks and control lines the notes tell somebody to probe first, from the chip that drives each to the CPU.
    [Theory]
    [InlineData("E", "/E")]
    [InlineData("Q", "/Q")]
    [InlineData("/RESET", "/~{RESET}")]
    [InlineData("/HALT", "/~{HALT}")]
    [InlineData("/IRQ", "/~{IRQ}")]
    [InlineData("/FIRQ", "/~{FIRQ}")]
    [InlineData("/NMI", "/~{NMI}")]
    [InlineData("R/W", "/R~{W}")]
    public async Task The_CPUs_control_pins_are_on_their_lines(string name, string net)
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        ComponentPinEntry pin = Assert.Single(this.Content.Board.ComponentPins, pin => pin.BoardLabel == "IC38" && pin.Name == name);

        Assert.Equal(net, NetOf(root, "IC38", pin.Pin));
    }

    // What the notes say of the two PIAs, the ACIA and the ROMs, read off the board: each line named there is on the pin named.
    [Theory]
    [InlineData("IC5", "PA7", "/PIAs/JCMP")]
    [InlineData("IC5", "CB1", "/Video/~{FS}")]
    [InlineData("IC5", "/IRQA", "/~{IRQ}")]
    [InlineData("IC5", "/CS2", "/P0")]
    [InlineData("IC8", "PA0", "/PIAs/TAPE")]
    [InlineData("IC8", "PA2", "/PIAs/DAC0")]
    [InlineData("IC8", "PB0", "/PIAs/~{BUSY}")]
    [InlineData("IC8", "PB1", "/PIAs/SBS")]
    [InlineData("IC8", "PB2", "/ROMSEL")]
    [InlineData("IC8", "PB3", "/PIAs/CSS")]
    [InlineData("IC8", "PB7", "/PIAs/~{A}G")]
    [InlineData("IC8", "CA2", "/PIAs/MOTOR")]
    [InlineData("IC8", "CB1", "/CART")]
    [InlineData("IC8", "/IRQB", "/~{FIRQ}")]
    [InlineData("IC8", "/CS2", "/P1")]
    [InlineData("IC11", "/CS1", "/P0")]
    [InlineData("IC34", "/CE", "/ROM0")]
    [InlineData("IC37", "/CE", "/ROM1")]
    [InlineData("IC39", "VCLK", "/VCLK")]
    public Task The_notes_say_what_the_board_wires(string label, string name, string net) => this.AssertWiredAsync(label, name, net);

    private protected async Task AssertWiredAsync(string label, string name, string net)
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        ComponentPinEntry pin = Assert.Single(this.Content.Board.ComponentPins, pin => pin.BoardLabel == label && pin.Name == name);

        Assert.Equal(net, NetOf(root, label, pin.Pin));
    }

    [Fact]
    public async Task Every_important_signal_is_a_net_of_the_board()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        KiCadNetChoices choices = KiCadNetNames.Choices(
            root.Pcb[0].Footprints.SelectMany(footprint => footprint.Pads).Where(pad => pad.Net is not null)
                .Select(pad => ((string?)pad.Net!.Name, (string?)pad.Net.NormalizedName, pad.Net.IsNoNet)));

        Assert.NotEmpty(this.Content.Board.KiCadImportantSignals);
        Assert.All(this.Content.Board.KiCadImportantSignals, signal => Assert.True(choices.Finds(signal.KiCadNetName), signal.DisplayName));
    }
}

// ###########################################################################################
// ISSUE 6: Ciaran Anscomb's own, with links and a second fire button.
// ###########################################################################################
public sealed class Dragon64Issue6ShippedDataTests() : Dragon64ShippedDataTests("Issue 6", 244)
{
    // Its line sync reaches PIA 0 through LK4, and the VDG's /MS goes to LK3.
    [Theory]
    [InlineData("IC5", "CA1", "/PIAs/~{PHS}")]
    [InlineData("IC10", "/MS", "/Video/~{MS}")]
    public Task Its_links_stand_between_the_chips(string label, string name, string net) => this.AssertWiredAsync(label, name, net);
}

// ###########################################################################################
// ISSUE 5: a faithful copy of the original, its tracks included (said by its maker, Julian Brown, 2026-12-24), without Issue 6's
// additions.
// ###########################################################################################
public sealed class Dragon64Issue5ShippedDataTests() : Dragon64ShippedDataTests("Issue 5", 237)
{
    // The three links' places are wired through: the line sync, /MS on the field sync, and Z7 straight to its resistor.
    [Theory]
    [InlineData("IC5", "CA1", "~{NHS}")]
    [InlineData("IC39", "/HS", "~{NHS}")]
    [InlineData("IC10", "/MS", "/Video/~{FS}")]
    [InlineData("IC10", "/FS", "/Video/~{FS}")]
    [InlineData("IC39", "Z7", "Net-(IC39-Z7)")]
    public Task What_Issue_6_links_is_wired_through(string label, string name, string net) => this.AssertWiredAsync(label, name, net);

    // *** THE WHOLE DIFFERENCE BETWEEN THE TWO, *** so a change made to one board and forgotten on the other fails here.
    [Fact]
    public void It_is_Issue_6_without_the_second_fire_button_and_three_links()
    {
        Dictionary<string, ComponentEntry> five = this.Content.Board.Components.ToDictionary(row => row.BoardLabel);
        Dictionary<string, ComponentEntry> six = ContentOf("Issue 6").Board.Components.ToDictionary(row => row.BoardLabel);

        Assert.Empty(five.Keys.Except(six.Keys));
        Assert.Equal(["C68", "C69", "L3", "L4", "LK1", "LK3", "LK4"], six.Keys.Except(five.Keys).Order(StringComparer.Ordinal));

        static string Said(ComponentEntry row) =>
            string.Join("|", row.FriendlyName, row.TechnicalNameOrValue, row.Category, row.Package, row.Purpose);

        Assert.Equal(
            ["IC10", "PL3", "PL5", "R72"],
            five.Keys.Where(label => Said(five[label]) != Said(six[label])).Order(StringComparer.Ordinal));
        Assert.Equal("22KΩ", five["R72"].TechnicalNameOrValue);
        Assert.Equal("5-pin DIN", five["PL3"].TechnicalNameOrValue);
    }

    // Issue 6 is a replica with changes, and its images say so; Issue 5 follows the original.
    [Fact]
    public void It_is_called_a_replica_nowhere()
    {
        Assert.Equal(["Top", "Bottom"], this.Content.Board.Schematics.Take(2).Select(picture => picture.SchematicName));
        Assert.DoesNotContain("replica", DataTreeJson.Write(BoardDocumentMapping.ToDocument(this.Content, name => name, [])), StringComparison.OrdinalIgnoreCase);
    }

    // A note naming a part this board does not have would send somebody looking for it.
    [Fact]
    public void No_note_names_a_part_only_Issue_6_has()
    {
        string[] gone = ["C68", "C69", "L3", "L4", "LK1", "LK3", "LK4"];

        Assert.All(this.Content.Board.Components, row =>
            Assert.DoesNotContain(gone, label => System.Text.RegularExpressions.Regex.IsMatch(row.Purpose, $@"\b{label}\b")));
    }
}
