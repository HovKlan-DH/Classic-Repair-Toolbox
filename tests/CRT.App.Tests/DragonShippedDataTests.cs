using System.Collections.Concurrent;
using System.Text;
using Handlers.DataHandling;
using Handlers.Geometry;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE DRAGON BOARDS AS THEY SHIP (2026-12-24, the Dragon 32 from 2026-12-25) - Assets/Data's "Dragon Data", made from their KiCad
// projects by CRT's own classes (KiCadComponentTable, DatasheetPins, KiCadFootprintMarks, BoardDocumentMapping). Every test here
// runs on EVERY board; what differs is said by the classes of Dragon64ShippedDataTests.cs and the two Dragon32...cs files.
//
// The board is data, so what can go wrong is data: a file missing from the store, a mark beside its component, a pin-out one pin
// out. The strongest check here is the netlist's: a chip's supply, ground, address and data pins, as CRT's datasheet pin-outs name
// them, are where the REAL board wires those very nets - two sources that know nothing of each other.
//
// No oscilloscope baselines yet: they need a working board, and come later through the "Contribute" tab.
// ###########################################################################################

// What a board is made of. `UnmappedFootprints` are its mounting holes; `NotOnThePcb` parts the schematic alone has; `NetPrefix` what
// its KiCad project puts before a net of its main sheet ("/" for "/A0"). `Ground` is what it calls ground, and `SupplyPins` how many
// ground and supply pins its chips have at least - none on a board whose chips are transistor arrays.
public sealed record DragonBoard(
    string Hardware, string Board, int Components, int UnmappedFootprints, int Sheets, int Chips, string Modulator, string NetPrefix, string[] NotOnThePcb,
    string Ground = "GND", int SupplyPins = 78);

public abstract class DragonShippedDataTests : IDisposable
{
    // The boards read once for the run, by id.
    private static readonly ConcurrentDictionary<string, Lazy<BoardDocument>> Documents = new();
    private static readonly ConcurrentDictionary<string, Lazy<BoardContent>> Contents = new();

    private readonly DragonBoard thisBoard;

    protected DragonShippedDataTests(DragonBoard board) => this.thisBoard = board;

    private string BoardId => IdOf(this.thisBoard.Hardware, this.thisBoard.Board);

    private protected BoardDocument Document => DocumentOf(this.BoardId);

    internal BoardContent Content => ContentOf(this.BoardId);

    private static readonly Lazy<string> DataRoot = new(FindDataRoot);

    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose()
    {
        this.thisWorkspace.Dispose();
        GC.SuppressFinalize(this);
    }

    private protected static string IdOf(string hardware, string board) => $"Dragon Data/{hardware}/{board}";

    private static BoardDocument DocumentOf(string boardId) =>
        Documents.GetOrAdd(boardId, id => new(() => DataTreeJson.ReadBoard(File.ReadAllText(BoardFile(id), Encoding.UTF8)))).Value;

    private protected static BoardContent ContentOf(string boardId) =>
        Contents.GetOrAdd(boardId, id => new(() => BoardDocumentMapping.ToContent(DocumentOf(id)))).Value;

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

    private protected static string StoredPath(BoardDocument.StoredFileRow file) =>
        Path.Combine([DataRoot.Value, .. DataTreeLayout.StoredFilePath(file.Sha256, file.Name).Split('/', '\\')]);

    // The board's KiCad project, its files put back under their own names - the sheets name each other.
    internal async Task<KiCadProjectRoot> ProjectAsync()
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

        Assert.Equal(this.thisBoard.Hardware, row.HardwareName);
        Assert.Equal(this.thisBoard.Board, row.BoardName);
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

        Assert.Equal(this.thisBoard.Sheets, root.Schematics.Count);
        Assert.Equal(["Bottom", .. Enumerable.Repeat("Sheet", this.thisBoard.Sheets), "Top"], root.Project.Views.Select(view => BoardKiCadFacts.SideOf(view).ToString()).Order());

        Assert.Equal(this.thisBoard.Components, this.Content.Board.Components.Count);
        Assert.Equal(this.thisBoard.Components - this.thisBoard.NotOnThePcb.Length + this.thisBoard.UnmappedFootprints, root.Pcb[0].Footprints.Count);
        Assert.Equal(
            KiCadComponentTable.Of(root).Select(component => component.Label).Concat(this.thisBoard.NotOnThePcb).Order(StringComparer.Ordinal),
            this.Content.Board.Components.Select(row => row.BoardLabel).Order(StringComparer.Ordinal));
    }

    // Marked by KiCad's own places under each image's alignment: a mark moved, or an alignment changed without them, fails here.
    [Fact]
    public async Task Every_component_is_marked_where_KiCad_has_it_on_every_image()
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        BoardData board = this.Content.Board;
        var unmarked = new BoardData { Schematics = board.Schematics, Components = board.Components };

        Assert.Equal(this.thisBoard.Sheets + 2, board.Schematics.Count);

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

        Assert.Equal(
            board.Components.Select(row => row.BoardLabel).Except(this.thisBoard.NotOnThePcb).Order(StringComparer.Ordinal),
            board.ComponentHighlights.Where(mark => mark.SchematicName == board.Schematics[0].SchematicName).Select(mark => mark.BoardLabel).Distinct().Order(StringComparer.Ordinal));
        Assert.Empty(board.Components.Select(row => row.BoardLabel).Except(board.ComponentHighlights.Select(mark => mark.BoardLabel)));
    }

    // The LM1889 is listed with its bare pins and nothing more, as on the ZX Spectrum's board (project decision, 2026-12-24).
    [Fact]
    public void Every_chip_but_the_LM1889_has_its_datasheets_pins()
    {
        ILookup<string, ComponentPinEntry> pins = this.Content.Board.ComponentPins.ToLookup(pin => pin.BoardLabel);

        Assert.Equal(this.thisBoard.Chips, this.Chips().Count());

        foreach (ComponentEntry chip in this.Chips())
        {
            DatasheetPinout? datasheet = DatasheetPins.PinoutOf(chip, pins[chip.BoardLabel].ToList());

            if (chip.TechnicalNameOrValue == this.thisBoard.Modulator)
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
                Assert.True(net == this.thisBoard.Ground, $"{pin.BoardLabel} pin {pin.Pin} ({pin.Name}) is on {net}");
                looked++;
            }
            else if (pin.Direction == "Power")
            {
                // The 4053 switches signals no lower than ground here, so its negative supply is tied to it.
                bool fits = supplies.Contains(net) || (pin.Name == "VEE" && net == this.thisBoard.Ground);
                Assert.True(fits, $"{pin.BoardLabel} pin {pin.Pin} ({pin.Name}) is on {net}");
                looked++;
            }
        }

        Assert.True(looked >= this.thisBoard.SupplyPins, $"only {looked} pins looked at");
    }

    private protected async Task AssertOnTheBusAsync(string label, int lines)
    {
        KiCadProjectRoot root = await this.ProjectAsync();
        var bus = this.Content.Board.ComponentPins
            .Where(pin => pin.BoardLabel == label && System.Text.RegularExpressions.Regex.IsMatch(pin.Name, @"^[ADO]\d+$"))
            .ToList();

        Assert.Equal(lines, bus.Count);
        Assert.All(bus, pin => Assert.Equal(this.thisBoard.NetPrefix + pin.Name.Replace('O', 'D'), NetOf(root, label, pin.Pin)));
    }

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
