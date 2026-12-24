using System.Text;
using Handlers.DataHandling;
using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON 64 ISSUE 6 AS IT SHIPS (2026-12-24) - Assets/Data's "Dragon Data/Dragon 64/Issue 6", made from Ciaran Anscomb's
// KiCad project by CRT's own classes (KiCadComponentTable, DatasheetPins, KiCadFootprintMarks, BoardDocumentMapping).
//
// The board is data, so what can go wrong is data: a file missing from the store, a mark beside its component, a pin-out one pin
// out. The strongest check here is the netlist's: a chip's supply, ground, address and data pins, as CRT's datasheet pin-outs name
// them, are where the REAL board wires those very nets - two sources that know nothing of each other.
//
// No oscilloscope baselines yet: they need a working board, and come later through the "Contribute" tab.
// ###########################################################################################
public sealed class Dragon64ShippedDataTests : IDisposable
{
    private const string BoardId = "Dragon Data/Dragon 64/Issue 6";

    private static readonly Lazy<string> DataRoot = new(FindDataRoot);

    private static readonly Lazy<BoardDocument> Document =
        new(() => DataTreeJson.ReadBoard(File.ReadAllText(BoardFile(), Encoding.UTF8)));

    private static readonly Lazy<BoardContent> Content = new(() => BoardDocumentMapping.ToContent(Document.Value));

    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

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

    private static string BoardFile() => Path.Combine([DataRoot.Value, .. DataTreeLayout.BoardFilePath(BoardId).Split('/')]);

    private static string StoredPath(BoardDocument.StoredFileRow file) =>
        Path.Combine([DataRoot.Value, .. DataTreeLayout.StoredFilePath(file.Sha256, file.Name).Split('/', '\\')]);

    // The board's KiCad project, its files put back under their own names - the sheets name each other.
    private async Task<KiCadProjectRoot> ProjectAsync()
    {
        const string prefix = "KiCad data/";
        var paths = new List<string>();

        foreach (BoardDocument.StoredFileRow file in Document.Value.Files.Where(file => file.Name.StartsWith(prefix, StringComparison.Ordinal)))
        {
            string path = Path.Combine(this.thisWorkspace.Root, file.Name[prefix.Length..]);
            File.Copy(StoredPath(file), path);
            paths.Add(path);
        }

        KiCadProjectBundle? bundle = await KiCadProjectLoader.LoadRawAsync(paths);

        return Assert.IsType<KiCadProjectRoot>(bundle?.Root);
    }

    private static string NetOf(KiCadProjectRoot root, string label, string pin) =>
        root.Pcb[0].Footprints.Single(footprint => footprint.Reference == label)
            .Pads.First(pad => pad.Number == pin).Net?.Name ?? string.Empty;

    private static IEnumerable<ComponentEntry> Chips() => Content.Value.Board.Components.Where(row => row.Category == "IC");

    [Fact]
    public void The_main_file_lists_the_board_once()
    {
        MainDocument main = DataTreeJson.ReadMain(File.ReadAllText(Path.Combine(DataRoot.Value, "Classic-Repair-Toolbox.v4.0.0.json"), Encoding.UTF8));
        MainDocument.BoardListingRow row = Assert.Single(main.Boards, board => board.BoardId == BoardId);

        Assert.Equal("Dragon 64", row.HardwareName);
        Assert.Equal("Issue 6", row.BoardName);
        Assert.Equal(row.HardwareName, Document.Value.HardwareName);
        Assert.Equal(row.BoardName, Document.Value.BoardName);
    }

    // A layout of its own would "change" the file the first time CRT or the server wrote it.
    [Fact]
    public void The_board_file_is_written_as_CRT_writes_it()
    {
        Assert.Equal(DataTreeJson.Write(Document.Value), File.ReadAllText(BoardFile(), Encoding.UTF8));
    }

    [Fact]
    public void Every_file_the_board_lists_is_in_the_store_with_its_own_bytes()
    {
        Assert.NotEmpty(Document.Value.Files);

        foreach (BoardDocument.StoredFileRow file in Document.Value.Files)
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
            BoardCheckRows.From(Content.Value.Board, null),
            new DiskFileLookup(DataRoot.Value, string.Empty, DataTreeLayout.BoardFilePath(BoardId)),
            BoardCheckScope.Everything);

        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems.Select(problem => problem.Message)));
    }

    [Fact]
    public async Task CRT_reads_the_KiCad_project_whole()
    {
        KiCadProjectRoot root = await this.ProjectAsync();

        Assert.Equal(5, root.Schematics.Count);
        Assert.Equal(["Bottom", "Sheet", "Sheet", "Sheet", "Sheet", "Sheet", "Top"], root.Project.Views.Select(view => BoardKiCadFacts.SideOf(view).ToString()).Order());

        // 244 components and the 5 mounting holes.
        Assert.Equal(249, root.Pcb[0].Footprints.Count);
        Assert.Equal(
            KiCadComponentTable.Of(root).Select(component => component.Label).Order(StringComparer.Ordinal),
            Content.Value.Board.Components.Select(row => row.BoardLabel).Order(StringComparer.Ordinal));
    }

    // Marked by KiCad's own places under each image's alignment: a mark moved, or an alignment changed without them, fails here.
    [Fact]
    public async Task Every_component_is_marked_where_KiCad_has_it_on_every_image()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        BoardData board = Content.Value.Board;
        var unmarked = new BoardData { Schematics = board.Schematics, Components = board.Components };

        Assert.Equal(7, board.Schematics.Count);

        foreach (BoardSchematicEntry picture in board.Schematics)
        {
            BoardDocument.StoredFileRow file = Document.Value.Files.Single(row => row.Name == picture.SchematicImageFile);
            KiCadMarkPlan plan = KiCadFootprintMarks.Plan(
                new BoardContent(unmarked, Content.Value.Calibrations, []), picture.SchematicName, root, ImagePixelSize.TryRead(StoredPath(file)));

            Assert.Null(plan.Problem);

            static string Said(ComponentHighlightEntry mark) => $"{mark.BoardLabel} {mark.X},{mark.Y} {mark.Width}x{mark.Height}";

            Assert.Equal(
                plan.Marks(unmarked).Select(Said).Order(StringComparer.Ordinal),
                board.ComponentHighlights.Where(mark => mark.SchematicName == picture.SchematicName).Select(Said).Order(StringComparer.Ordinal));
        }

        Assert.Equal(board.Components.Count, board.ComponentHighlights.Where(mark => mark.SchematicName == "Top (replica)").Select(mark => mark.BoardLabel).Distinct().Count());
    }

    // The LM1889N is listed with its bare pins and nothing more, as on the ZX Spectrum's board (project decision, 2026-12-24).
    [Fact]
    public void Every_chip_but_the_LM1889N_has_its_datasheets_pins()
    {
        ILookup<string, ComponentPinEntry> pins = Content.Value.Board.ComponentPins.ToLookup(pin => pin.BoardLabel);

        Assert.Equal(40, Chips().Count());

        foreach (ComponentEntry chip in Chips())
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

        foreach (ComponentPinEntry pin in Content.Value.Board.ComponentPins.Where(pin => Chips().Any(chip => chip.BoardLabel == pin.BoardLabel)))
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
        var bus = Content.Value.Board.ComponentPins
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
        ComponentPinEntry pin = Assert.Single(Content.Value.Board.ComponentPins, pin => pin.BoardLabel == "IC38" && pin.Name == name);

        Assert.Equal(net, NetOf(root, "IC38", pin.Pin));
    }

    // What the notes say of the two PIAs, the ACIA and the ROMs, read off the board: each line named there is on the pin named.
    [Theory]
    [InlineData("IC5", "PA7", "/PIAs/JCMP")]
    [InlineData("IC5", "CA1", "/PIAs/~{PHS}")]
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
    public async Task The_notes_say_what_the_board_wires(string label, string name, string net)
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        ComponentPinEntry pin = Assert.Single(Content.Value.Board.ComponentPins, pin => pin.BoardLabel == label && pin.Name == name);

        Assert.Equal(net, NetOf(root, label, pin.Pin));
    }

    [Fact]
    public async Task Every_important_signal_is_a_net_of_the_board()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        KiCadNetChoices choices = KiCadNetNames.Choices(
            root.Pcb[0].Footprints.SelectMany(footprint => footprint.Pads).Where(pad => pad.Net is not null)
                .Select(pad => ((string?)pad.Net!.Name, (string?)pad.Net.NormalizedName, pad.Net.IsNoNet)));

        Assert.NotEmpty(Content.Value.Board.KiCadImportantSignals);
        Assert.All(Content.Value.Board.KiCadImportantSignals, signal => Assert.True(choices.Finds(signal.KiCadNetName), signal.DisplayName));
    }
}
