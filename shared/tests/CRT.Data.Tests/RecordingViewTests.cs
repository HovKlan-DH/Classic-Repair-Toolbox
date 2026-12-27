using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// The view a baseline's picture is drawn of its recording by (RecordingView; owner request, 2026-12-02), as text and back - and wherever
// its row is carried.
public sealed class RecordingViewTests
{
    private static readonly RecordingView View = new(5.63e-7, 1, 0.75, 2.6033e-5, 0.4, "falling");

    [Fact]
    public void A_view_is_read_back_as_it_was_written()
    {
        Assert.Equal("timeDiv=5.63E-07; voltsDiv=1; trigger=0.75; edge=falling; triggerAt=2.6033E-05; zero=0.4", View.ToText());
        Assert.Equal(View, RecordingView.TryRead(View.ToText()));
        Assert.Equal(View with { TriggerLevel = null }, RecordingView.TryRead((View with { TriggerLevel = null }).ToText()));
        Assert.Equal(View with { Edge = null }, RecordingView.TryRead((View with { Edge = null }).ToText()));
        Assert.Equal(View, RecordingView.TryRead(View.ToText().Replace("edge=falling", " Edge = FALLING ", StringComparison.Ordinal)));

        // A pulse's width, triggered on (owner request, 2026-12-03).
        RecordingView pulse = View with { Pulse = new PulseTrigger(false, true, 1.2e-6) };
        Assert.Equal(
            "timeDiv=5.63E-07; voltsDiv=1; trigger=0.75; edge=falling; pulse=low>1.2E-06; triggerAt=2.6033E-05; zero=0.4", pulse.ToText());
        Assert.Equal(pulse, RecordingView.TryRead(pulse.ToText()));

        // A number with no short form.
        RecordingView long1 = View with { SecondsPerDivision = 1.0 / 3e6, TriggerSeconds = 0.1 + 0.2 };
        Assert.Equal(long1, RecordingView.TryRead(long1.ToText()));
    }

    // Zoomed where the pointer was, the trigger stands off the middle (owner request, 2026-12-04) - said only then, so every view kept with
    // its trigger in the middle keeps its text.
    [Fact]
    public void A_trigger_off_the_middle_is_kept_and_one_in_it_says_nothing()
    {
        RecordingView offset = View with { TimeOffset = -1.1e-6 };
        Assert.Equal("timeDiv=5.63E-07; voltsDiv=1; trigger=0.75; edge=falling; triggerAt=2.6033E-05; offset=-1.1E-06; zero=0.4", offset.ToText());
        Assert.Equal(offset, RecordingView.TryRead(offset.ToText()));
        Assert.DoesNotContain("offset", View.ToText(), StringComparison.Ordinal);
        Assert.Equal(0, RecordingView.TryRead(View.ToText())!.TimeOffset);
    }

    // Whatever was typed into the table's cell: no view, so the picture is drawn as captured - never an exception, nor a picture of nonsense.
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("zoomed in")]
    [InlineData("timeDiv=1E-06")]
    [InlineData("voltsDiv=1")]
    [InlineData("timeDiv=0; voltsDiv=1")]
    [InlineData("timeDiv=-1; voltsDiv=1")]
    [InlineData("timeDiv=1E-06; voltsDiv=0")]
    [InlineData("timeDiv=NaN; voltsDiv=1")]
    [InlineData("timeDiv=1E-06; voltsDiv=Infinity")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; zero=1E300")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; triggerAt=1E300")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; offset=-1E300")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; offset=x")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; edge=sideways")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; edge=")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; edge=rising; edge=falling")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; pulse=wide")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; pulse=high<1E300")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; pulse=high<1E-06; pulse=low<1E-06")]
    [InlineData("timeDiv=1E-06; voltsDiv=1; trigger=1E300")]
    [InlineData("timeDiv=1E300; voltsDiv=1")]
    [InlineData("timeDiv=1E-06; timeDiv=2E-06; voltsDiv=1")]
    [InlineData("timeDiv=1,5; voltsDiv=1")]
    public void What_is_no_view_is_none(string? text) => Assert.Null(RecordingView.TryRead(text));

    // In any order and with spaces; what a later CRT adds is passed over.
    [Fact]
    public void A_view_is_read_in_any_order_and_what_it_does_not_know_is_passed_over()
    {
        Assert.Equal(
            new RecordingView(1e-6, 2, null, 0, 0),
            RecordingView.TryRead(" voltsDiv = 2 ;timeDiv=1e-6; cursor=3 ;"));
    }

    private static ComponentImageEntry Baseline(string recording = "a.crtrec", string view = "timeDiv=1E-06; voltsDiv=1") => new()
    {
        BoardLabel = "U8", Pin = "1", Name = "A0", File = "a.png", Recording = recording, ThumbnailView = view,
    };

    private static BoardData Board(ComponentImageEntry image) => new()
    {
        Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC" }],
        ComponentImages = [image],
    };

    // It stays with its row, and goes with the recording it is of: captured again it is of another, and with none there is nothing to view.
    [Fact]
    public void A_view_stays_with_its_recording()
    {
        string view = Baseline().ThumbnailView;

        Assert.Equal(view, Baseline().WithBoardLabel("U9").ThumbnailView);
        Assert.Equal(view, Baseline().WithExpectedReading("High").ThumbnailView);
        Assert.Equal(view, Baseline().FiledAs("U9", "PAL", "b.png").ThumbnailView);
        Assert.Equal(view, Baseline().WithRecording("b.crtrec").ThumbnailView);
        Assert.Empty(Baseline().WithRecording("").ThumbnailView);
        Assert.Empty(Baseline().WithCapture("b.png", "1us", "1V", "1V").ThumbnailView);
        Assert.Empty(Baseline().WithCapture("", "1us", "1V", "1V").WithRecording("b.crtrec").ThumbnailView);
        Assert.Equal("other", Baseline().WithThumbnailView("other").ThumbnailView);

        BoardData board = Board(Baseline());
        Assert.Same(board, ComponentPaneEdits.WithBaselines(board, "U8", null, [Baseline()]));
        Assert.Equal("other", ComponentPaneEdits.WithBaselines(board, "U8", null, [Baseline(view: " other ")]).ComponentImages[0].ThumbnailView);
        Assert.Empty(ComponentPaneEdits.WithBaselines(board, "U8", null, [Baseline(recording: "")]).ComponentImages[0].ThumbnailView);
    }

    // In the board file, written only where there is one, and in the table; a change of it is a change of the baseline.
    [Fact]
    public void A_view_is_kept_in_the_board_file_and_counts_as_a_change()
    {
        BoardData board = Board(Baseline());
        static BoardDocument Written(BoardData board) =>
            BoardDocumentMapping.ToDocument(new BoardContent(board, [], []), name => name, []);

        Assert.Equal(board.ComponentImages[0].ThumbnailView, BoardDocumentMapping.ToContent(Written(board)).Board.ComponentImages[0].ThumbnailView);
        Assert.Contains("\"thumbnailView\"", DataTreeJson.Write(Written(board)), StringComparison.Ordinal);
        Assert.DoesNotContain("thumbnailView", DataTreeJson.Write(Written(Board(Baseline(view: "")))), StringComparison.Ordinal);

        Assert.Contains(BoardWorkbookSchema.ColThumbnailView, BoardWorkbookSchema.ComponentImages.ColumnOrder);
        BoardRowChange change = Assert.Single(BoardDataDiffer.Compare(Board(Baseline(view: "")), board), change => change.Section == "Component images");
        Assert.Equal(BoardRowChangeKind.Modified, change.Kind);
    }

    // Cloned to another board it comes with its recording, and stays behind with one that did not come.
    [Fact]
    public void A_clone_brings_the_view_along_with_its_recording()
    {
        BoardData target = new() { Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC" }] };
        var both = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["a.png"] = "a.png", ["a.crtrec"] = "a 2.crtrec" };
        var picture = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["a.png"] = "a.png" };

        Assert.Equal(Baseline().ThumbnailView, ComponentClone.Apply(target, "U8", Board(Baseline()), "U8", "PAL", both).ComponentImages[0].ThumbnailView);
        Assert.Empty(ComponentClone.Apply(target, "U8", Board(Baseline()), "U8", "PAL", picture).ComponentImages[0].ThumbnailView);
    }
}
