using Avalonia;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.KiCad;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

// A board whose "Board layout" picture is the fixture's PCB seen from the top and whose
// "Schematics 1 of 2" is its main sheet, both fetched from the server as a phone would. The board
// picture is 413 x 113 pixels: world (x, y) is pixel ((x - 9.2) * 10, (y - 9.2) * 10).
public sealed class SchematicTracesTests : IDisposable
{
    private static readonly Size BoardPicture = new(413, 113);

    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly BoardFile board = Fixtures.Board();
    private readonly BoardTraces traces;
    private readonly SchematicViewModel layout;
    private readonly SchematicViewModel sheet;

    public SchematicTracesTests()
    {
        this.board.Schematics[0].CadName = "board - PCB Top";
        this.board.Schematics[1].CadName = "main";
        KiCadFixtures.PutOn(this.server, this.board);

        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        this.traces = new BoardTraces(data, this.board);
        this.layout = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), this.board, Fixtures.BoardTitle, this.board.Schematics[0], this.traces);
        this.sheet = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), this.board, Fixtures.BoardTitle, this.board.Schematics[1], this.traces);
    }

    public void Dispose()
    {
        this.traces.Dispose();
        this.server.Dispose();
        this.cache.Dispose();
    }

    private static Point Pixel(double x, double y) => new((x - 9.2) * 10, (y - 9.2) * 10);

    private async Task LoadBothAsync()
    {
        await this.layout.LoadTracesAsync(SchematicTracesTests.BoardPicture);
        await this.sheet.LoadTracesAsync(new Size(900, 950));
    }

    [Fact]
    public async Task A_picture_with_KiCad_data_says_a_trace_can_be_tapped()
    {
        Assert.DoesNotContain("trace", this.layout.Hint);

        await this.LoadBothAsync();

        Assert.True(this.layout.HasTraces);
        Assert.Contains("or a trace to follow it", this.layout.Hint);
        Assert.Null(this.layout.TraceNote);
    }

    // Traced on the board picture, it is traced on the sheet too, and a second tap lets it go.
    [Fact]
    public async Task A_tap_on_a_track_traces_its_net_on_every_picture_of_the_board()
    {
        await this.LoadBothAsync();

        this.layout.SelectAtCommand.Execute(new ImageTap(SchematicTracesTests.Pixel(15, 10.3), Reach: 5));
        await Task.WhenAll(this.layout.Drawn, this.sheet.Drawn);

        Assert.Equal("A0", this.layout.TracedText);
        Assert.True(this.sheet.ShowsTraced);
        Assert.False(this.layout.Traces!.IsEmpty);
        Assert.False(this.sheet.Traces!.IsEmpty);
        Assert.Null(this.layout.Selected);

        this.layout.SelectAtCommand.Execute(new ImageTap(SchematicTracesTests.Pixel(15, 10.3), Reach: 5));
        await Task.WhenAll(this.layout.Drawn, this.sheet.Drawn);

        Assert.Null(this.sheet.TracedText);
        Assert.True(this.layout.Traces.IsEmpty);
    }

    [Fact]
    public async Task Clear_lets_every_traced_net_go_and_its_names_read_as_on_the_board()
    {
        await this.LoadBothAsync();
        this.layout.Trace("/CPU/~{RESET}");
        this.layout.Trace("GND");

        Assert.Equal("/RESET, GND", this.sheet.TracedText);

        this.sheet.ClearTracedCommand.Execute(null);

        Assert.False(this.layout.ShowsTraced);
        Assert.Empty(this.traces.Traced);
    }

    // A component's rectangle is tapped before the copper under it; beside both, nothing is.
    [Fact]
    public async Task A_tap_on_a_component_still_opens_it_and_a_tap_on_nothing_closes_it()
    {
        await this.LoadBothAsync();

        this.layout.SelectAtCommand.Execute(new ImageTap(new Point(150, 220), Reach: 5));
        await this.layout.Drawn;

        Assert.Equal("U7", this.layout.Selected?.Title.Split(' ')[0]);
        Assert.Empty(this.traces.Traced);

        this.layout.SelectAtCommand.Execute(new ImageTap(SchematicTracesTests.Pixel(15, 16), Reach: 5));

        Assert.Null(this.layout.Selected);
        Assert.Empty(this.traces.Traced);
    }

    // The board names its KiCad files; a picture of no KiCad view says nothing of traces.
    [Fact]
    public async Task A_picture_of_no_KiCad_view_has_no_traces()
    {
        this.board.Schematics[1].CadName = "No such sheet";

        await this.sheet.LoadTracesAsync(new Size(900, 950));

        Assert.False(this.sheet.HasTraces);
        Assert.DoesNotContain("trace", this.sheet.Hint);
    }

    [Fact]
    public async Task KiCad_files_that_cannot_be_fetched_cost_the_traces_not_the_picture()
    {
        this.board.Files.Single(f => f.Name.EndsWith(".kicad_pcb", StringComparison.Ordinal)).Sha256 = new string('0', 64);

        await this.layout.LoadTracesAsync(SchematicTracesTests.BoardPicture);

        Assert.False(this.layout.HasTraces);
        Assert.StartsWith("The KiCad traces could not be loaded.", this.layout.TraceNote);
    }
}
