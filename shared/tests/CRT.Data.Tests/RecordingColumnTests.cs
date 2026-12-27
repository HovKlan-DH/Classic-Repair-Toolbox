using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// A baseline's "Recording" (2026-12-02) wherever a row's file is followed: kept with the row, cited by the board, never
// dropped by a draft's write, put back by "Undo changes to", brought along by a clone - and what the checks say of it.
public sealed class RecordingColumnTests
{
    private const string Picture = "Scope baseline/U8_1.png";
    private const string Recording = "Scope baseline/U8_1.crtrec";

    private static ComponentImageEntry Baseline(string file = Picture, string recording = Recording) => new()
    {
        BoardLabel = "U8", Pin = "1", Name = "A0", File = file, Recording = recording,
    };

    private static BoardData Board(params ComponentImageEntry[] images) => new()
    {
        Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC" }],
        ComponentImages = [.. images],
    };

    [Fact]
    public void A_recording_is_a_file_its_board_cites()
    {
        BoardData board = Board(Baseline());

        Assert.Equal([Recording, Picture], SubmissionManifestBuilder.CollectReferencedFiles(board));
        Assert.Contains(Recording, DraftFiles.CitedNames(board));
    }

    // Edited in the pane, relabelled or given a reading, it stays; captured again, the recording of the capture before goes.
    [Fact]
    public void A_recording_stays_with_its_row_until_it_is_captured_again()
    {
        Assert.Equal(Recording, Baseline().WithBoardLabel("U9").Recording);
        Assert.Equal(Recording, Baseline().WithExpectedReading("High").Recording);
        Assert.Equal(Recording, Baseline().FiledAs("U9", "PAL", "other.png").Recording);
        Assert.Empty(Baseline().WithCapture("new.png", "1us", "1V", "1V").Recording);

        BoardData board = Board(Baseline());
        BoardData noted = ComponentPaneEdits.WithBaselines(board, "U8", null, [new ComponentImageEntry { Pin = "1", Name = "A0", File = Picture, Recording = $" {Recording} ", Note = "Warm" }]);

        Assert.Equal((Recording, "Warm"), (noted.ComponentImages[0].Recording, noted.ComponentImages[0].Note));

        // Taken off, it is a change; the same one is none.
        Assert.Same(board, ComponentPaneEdits.WithBaselines(board, "U8", null, [Baseline()]));
        Assert.NotSame(board, ComponentPaneEdits.WithBaselines(board, "U8", null, [Baseline(recording: "")]));
    }

    // A draft's change is counted, reviewed and credited like any other column's.
    [Fact]
    public void A_recording_is_a_change_of_its_baseline()
    {
        BoardData published = Board(Baseline(recording: ""));
        BoardData draft = Board(Baseline());

        BoardRowChange change = Assert.Single(BoardDataDiffer.Compare(published, draft), change => change.Section == "Component images");
        Assert.Contains(BoardWorkbookSchema.ColRecording, BoardWorkbookSchema.ComponentImages.ColumnOrder);
        Assert.Equal(BoardRowChangeKind.Modified, change.Kind);
    }

    [Fact]
    public void A_baseline_needs_a_picture_or_a_recording()
    {
        static IReadOnlyList<string> Problems(ComponentImageEntry row, BoardCheckScope scope = BoardCheckScope.Submission) =>
            BoardDataChecks.Check(BoardCheckRows.From(Board(row), published: null), new SuppliedFileLookup([Picture, Recording]), scope)
                .Where(problem => problem.Level == BoardProblemLevel.Error)
                .Select(problem => problem.Code)
                .ToList();

        Assert.Empty(Problems(Baseline()));
        Assert.Empty(Problems(Baseline(file: "")));
        Assert.Empty(Problems(Baseline(recording: "")));
        Assert.Contains("file.unreferenced", Problems(Baseline(file: "", recording: "")));

        // Its own kind of file, and that kind nowhere else - the table's check as the server's.
        foreach (BoardCheckScope scope in Enum.GetValues<BoardCheckScope>())
        {
            Assert.Contains("recording.type", Problems(Baseline(recording: Picture), scope));
            Assert.Contains("recording.elsewhere", Problems(Baseline(file: Recording, recording: ""), scope));
            Assert.Contains("file.missing", Problems(Baseline(recording: "Scope baseline/gone.crtrec"), scope));
        }
    }

    [Fact]
    public void A_recording_is_one_of_the_tables_baseline_columns()
    {
        Assert.Empty(ComponentImageKinds.ImageSourceOf(Baseline(file: "", recording: "")));
        Assert.Equal(Picture, ComponentImageKinds.ImageSourceOf(Baseline()));
        Assert.Equal(Recording, ComponentImageKinds.ImageSourceOf(Baseline(file: " ")));
    }

    // The published board's own rows bring it back, and a recording replaced under its own name is a change that goes back.
    [Fact]
    public void Undo_changes_to_brings_a_recording_back()
    {
        static Dictionary<string, BoardDocument.StoredFileRow> Files(string sha) => new(StringComparer.OrdinalIgnoreCase)
        {
            [Recording] = new BoardDocument.StoredFileRow { Name = Recording, Sha256 = new string(sha[0], 64), Size = 9 },
        };

        BoardData board = Board(Baseline());

        Assert.Equal([Recording], ComponentRevert.ReplacedFiles(board, board, "U8", Files("a"), Files("b")));
        Assert.Empty(ComponentRevert.ReplacedFiles(board, board, "U8", Files("a"), Files("a")));
    }

    // ###########################################################################################
    // Cloned from another board: along with its row, under the name it has here. One that did not come leaves a baseline
    // with a picture as it is without it - one that is only a recording is left out.
    // ###########################################################################################
    [Fact]
    public void A_clone_brings_the_recording_along()
    {
        BoardData target = Board();
        BoardData source = Board(Baseline(), new ComponentImageEntry { BoardLabel = "U8", Pin = "2", Name = "A1", Recording = "Scope baseline/U8_2.crtrec" });

        Assert.Equal(
            [Picture, Recording, "Scope baseline/U8_2.crtrec"],
            ComponentClone.FilesCited(target, "U8", source, "U8", "PAL"));

        BoardData all = ComponentClone.Apply(target, "U8", source, "U8", "PAL", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            [Picture] = Picture, [Recording] = "Scope baseline/U8_1 2.crtrec", ["Scope baseline/U8_2.crtrec"] = "Scope baseline/U8_2.crtrec",
        });

        Assert.Equal(["Scope baseline/U8_1 2.crtrec", "Scope baseline/U8_2.crtrec"], all.ComponentImages.Select(row => row.Recording));

        BoardData without = ComponentClone.Apply(target, "U8", source, "U8", "PAL", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { [Picture] = Picture });

        ComponentImageEntry kept = Assert.Single(without.ComponentImages);
        Assert.Equal((Picture, string.Empty), (kept.File, kept.Recording));
    }

    // ###########################################################################################
    // NO CRT BEFORE 4.1 DOWNLOADS ONE: the manifest every CRT syncs against lists none - the pictures beside it as before.
    // ###########################################################################################
    [Fact]
    public void The_data_manifest_lists_no_recording()
    {
        using var workspace = new TempWorkspace();
        workspace.WriteFile("Data/Files/ab/ab1.crtrec", "a recording");
        workspace.WriteFile("Data/Files/ab/ab2.png", "a picture");

        Assert.Equal(["Files/ab/ab2.png"], DataChecksumManifest.Scan(workspace.Path_("Data"), "https://example.org/Data").Select(entry => entry.File));
    }

    // Not on this computer - opted out of - it is the board's all the same: no error on its cell.
    [Fact]
    public void A_recording_the_board_lists_need_not_be_on_this_computer()
    {
        using var workspace = new TempWorkspace();
        string draft = Directory.CreateDirectory(workspace.Path_("Drafts", "board")).FullName;
        Directory.CreateDirectory(workspace.Path_("Data"));
        StoredFiles.WriteBoard(
            Path.Combine(draft, DataTreeLayout.BoardFileName),
            new BoardDocument.StoredFileRow { Name = Recording, Sha256 = new string('a', 64), Size = 240_000 },
            new BoardDocument.StoredFileRow { Name = Picture, Sha256 = new string('b', 64), Size = 5 });

        var lookup = new DiskFileLookup(workspace.Path_("Data"), draft);

        Assert.Equal(BoardFileState.Found, lookup.Check(Recording).State);
        Assert.Equal(BoardFileState.Missing, lookup.Check(Picture).State);
        Assert.Equal(BoardFileState.Missing, lookup.Check("Scope baseline/other.crtrec").State);
    }
}
