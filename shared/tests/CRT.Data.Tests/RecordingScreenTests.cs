using System.Text;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE BOARD'S DEEP CAPTURE SCREENS (RecordingScreen; owner requests, 2026-12-08: "make the data used for the baseline image as a hard
// requirement to download? Then it will always have at least a static image and how the graph/measurement looks like", then "one JSON
// file per board for these deep captures without the full data"): the one file read back as it was written, always the same bytes, and
// refused when it is not one - it comes from another server; an entry found by its recording and view; the rows naming the file, and
// every place that keeps it out of what a contributor did: the checks, the count of changes, "Undo changes to" and "Review changes".
// ###########################################################################################
public sealed class RecordingScreenTests
{
    private const string Recording = "Scope baseline/U8_12_RAS.crtrec";

    private static RecordingScreenHeader Header(int columns = 400) => new()
    {
        Columns = columns, ScreenDivisions = 14, SecondsPerDivision = 2e-4, TimeOffset = 1e-5, VoltsPerDivision = 1, ZeroVolts = -2, TriggerLevel = 1.5,
        TriggerSlope = "POS", VoltsPerCode = 0.04, ZeroCode = 100, Measured = true, Maximum = 4.3, Minimum = -0.1, Average = 2.1, Top = 4.2, Base = 0,
        Frequency = 1000, Duty = 50,
    };

    private static (byte[] Least, byte[] Most) Columns(int columns = 400)
    {
        var least = new byte[columns];
        var most = new byte[columns];

        for (int i = 0; i < columns; i++)
        {
            least[i] = (byte)(i % 250);
            most[i] = (byte)Math.Min(255, (i % 250) + 5);
        }

        // A column the trace does not reach: its least above its most.
        least[7] = byte.MaxValue;
        most[7] = 0;
        return (least, most);
    }

    private static RecordingScreenEntry Entry(string recording = Recording, string view = "", int columns = 400)
    {
        (byte[] least, byte[] most) = Columns(columns);
        return RecordingScreen.Entry(recording, view, Header(columns), least, most);
    }

    private static byte[] File(params RecordingScreenEntry[] entries) => RecordingScreen.Write(entries);

    private static bool Reads(byte[] file, out string reason) => RecordingScreen.TryRead(file, out _, out reason);

    private static byte[] Edited(byte[] file, string written, string instead)
    {
        string text = Encoding.UTF8.GetString(file);
        Assert.Contains(written, text, StringComparison.Ordinal);
        return Encoding.UTF8.GetBytes(text.Replace(written, instead, StringComparison.Ordinal));
    }

    // ------------------------------------------------------------------ The file

    [Fact]
    public void Every_screen_is_read_back_as_it_was_written()
    {
        RecordingScreenEntry zoomed = Entry(view: "tdiv=0.0005");
        byte[] file = File(Entry(), zoomed, Entry("Scope baseline/U8_13_CAS.crtrec"));

        Assert.True(RecordingScreen.TryRead(file, out IReadOnlyList<RecordingScreenEntry> entries, out string reason), reason);
        Assert.Equal(3, entries.Count);

        RecordingScreenEntry read = RecordingScreen.Find(entries, Recording, "tdiv=0.0005")!;
        Assert.Equal(zoomed, read);
        Assert.Equal(Header(), read.Screen);

        (byte[] least, byte[] most) = Columns();
        Assert.True(RecordingScreen.TryUnpack(read, out byte[] leastRead, out byte[] mostRead, out reason), reason);
        Assert.Equal(least, leastRead);
        Assert.Equal(most, mostRead);
    }

    // ###########################################################################################
    // THE SAME SCREENS ARE ALWAYS THE SAME BYTES - one a line, in the order of their recordings and views, "\n", no BOM - so a board
    // whose captures are as they were is no new file, and a person reading it sees a screen a line.
    // ###########################################################################################
    [Fact]
    public void The_same_screens_are_always_the_same_bytes_a_screen_a_line()
    {
        RecordingScreenEntry first = Entry();
        RecordingScreenEntry second = Entry("Scope baseline/U8_13_CAS.crtrec");

        byte[] file = File(second, first);

        Assert.Equal(File(first, second), file);
        Assert.NotEqual(0xEF, file[0]);

        string[] lines = Encoding.UTF8.GetString(file).Split('\n');
        Assert.Equal(["{\"formatVersion\":1,\"screens\":[", "]}", string.Empty], [lines[0], lines[^2], lines[^1]]);
        Assert.StartsWith("{\"recording\":\"Scope baseline/U8_12_RAS.crtrec\"", lines[1], StringComparison.Ordinal);
        Assert.StartsWith("{\"recording\":\"Scope baseline/U8_13_CAS.crtrec\"", lines[2], StringComparison.Ordinal);

        Assert.True(Reads(File(), out string reason), reason);
        Assert.Equal("{\"formatVersion\":1,\"screens\":[]}\n", Encoding.UTF8.GetString(File()));
    }

    // Measured on the owner's 41 deep captures (2026-12-08): some 3 KB a capture. A trace as noisy as any is still within an entry.
    [Fact]
    public void A_screen_of_crts_width_is_small_and_one_as_noisy_as_any_is_still_one()
    {
        RecordingScreenEntry crts = Entry(columns: RecordingScreen.Columns);
        Assert.True(File(crts).Length < 6 * 1024, $"{File(crts).Length} bytes");

        var noisyLeast = new byte[RecordingScreen.MaximumColumns];
        var noisyMost = new byte[RecordingScreen.MaximumColumns];
        new Random(5).NextBytes(noisyLeast);
        new Random(6).NextBytes(noisyMost);

        RecordingScreenEntry noisy = RecordingScreen.Entry(Recording, string.Empty, Header(RecordingScreen.MaximumColumns), noisyLeast, noisyMost);
        Assert.True(Reads(File(noisy), out string reason), reason);
    }

    [Fact]
    public void A_file_of_a_newer_kind_is_said_to_be_one()
    {
        Assert.False(Reads(Edited(File(Entry()), "\"formatVersion\":1", "\"formatVersion\":2"), out string reason));
        Assert.Contains("newer", reason, StringComparison.Ordinal);
    }

    // ###########################################################################################
    // *** WHAT A FILE SAYS IS NEVER TRUSTED ***: it comes from another server - a file larger than any, more screens than any board has,
    // two of one capture, a screen of no recording, a scale no screen has, a trace not exactly as long as its screen says.
    // ###########################################################################################
    [Theory]
    [InlineData("\"columns\":400", "\"columns\":100000000")]
    [InlineData("\"columns\":400", "\"columns\":1")]
    [InlineData("\"columns\":400", "\"columns\":399")]
    [InlineData("\"columns\":400", "\"columns\":401")]
    [InlineData("\"voltsPerDivision\":1", "\"voltsPerDivision\":0")]
    [InlineData("\"secondsPerDivision\":0.0002", "\"secondsPerDivision\":-1")]
    [InlineData("\"screenDivisions\":14", "\"screenDivisions\":3")]
    [InlineData("\"duty\":50", "\"duty\":150")]
    [InlineData("\"triggerSlope\":\"POS\"", "\"triggerSlope\":\"P O S\"")]
    [InlineData("U8_12_RAS.crtrec", "U8_12_RAS.png")]
    [InlineData("\"trace\":\"", "\"trace\":\"!")]
    [InlineData("\"formatVersion\":1,", "")]
    [InlineData("\"screens\":[", "\"screens\":[null,")]
    public void A_file_that_is_no_screens_is_refused(string written, string instead)
    {
        Assert.True(Reads(File(Entry()), out string reason), reason);
        Assert.False(Reads(Edited(File(Entry()), written, instead), out reason));
        Assert.NotEmpty(reason);
    }

    [Fact]
    public void Two_screens_of_one_capture_too_many_screens_or_a_file_larger_than_any_are_refused()
    {
        RecordingScreenEntry entry = Entry();

        // The same recording in other capitals is the same recording.
        byte[] twice = Edited(File(entry, Entry("Scope baseline/other.crtrec")), "Scope baseline/other.crtrec", "scope baseline/U8_12_ras.CRTREC");
        Assert.False(Reads(twice, out string reason));
        Assert.Contains("two screens", reason, StringComparison.Ordinal);

        string line = JsonLine(entry);
        var many = new StringBuilder("{\"formatVersion\":1,\"screens\":[");

        for (int i = 0; i <= RecordingScreen.MaximumEntries; i++)
        {
            many.Append(i == 0 ? "\n" : ",\n").Append(line.Replace("U8_12_RAS", $"U8_{i}", StringComparison.Ordinal));
        }

        many.Append("\n]}\n");
        Assert.False(Reads(Encoding.UTF8.GetBytes(many.ToString()), out reason));

        Assert.False(Reads([.. File(entry), .. new byte[RecordingScreen.MaximumBytes]], out _));
        Assert.False(Reads(Encoding.UTF8.GetBytes("{ not json"), out _));
        Assert.False(Reads(Encoding.UTF8.GetBytes("[]"), out _));
    }

    private static string JsonLine(RecordingScreenEntry entry) => Encoding.UTF8.GetString(File(entry)).Split('\n')[1];

    [Fact]
    public void Writing_a_screen_that_is_none_or_one_capture_twice_is_the_callers_mistake()
    {
        (byte[] least, byte[] most) = Columns();

        Assert.Throws<ArgumentException>(() => RecordingScreen.Entry(Recording, string.Empty, Header(columns: 401), least, most));
        Assert.Throws<ArgumentException>(() => RecordingScreen.Entry(Recording, string.Empty, Header() with { VoltsPerCode = 0 }, least, most));
        Assert.Throws<ArgumentException>(() => RecordingScreen.Entry("Scope baseline/U8_12.png", string.Empty, Header(), least, most));
        Assert.Throws<ArgumentException>(() => RecordingScreen.Write([Entry(), Entry(" scope baseline/u8_12_ras.crtrec ", " ")]));
    }

    // ------------------------------------------------------------------ Finding a capture's screen

    [Fact]
    public void A_screen_is_found_by_its_recording_and_view()
    {
        IReadOnlyList<RecordingScreenEntry> entries = [Entry(), Entry(view: "tdiv=0.0005")];

        // A recording named in other capitals is the same recording (a board's names ignore them); a view of spaces is as captured.
        Assert.Same(entries[0], RecordingScreen.Find(entries, "scope baseline/u8_12_ras.CRTREC", "  "));
        Assert.Same(entries[1], RecordingScreen.Find(entries, Recording, " tdiv=0.0005 "));
        Assert.Null(RecordingScreen.Find(entries, Recording, "tdiv=0.001"));
        Assert.Null(RecordingScreen.Find(entries, "Scope baseline/U8_13_CAS.crtrec", string.Empty));
        Assert.Null(RecordingScreen.Find(entries, string.Empty, string.Empty));
    }

    [Fact]
    public void The_file_is_known_by_its_name_and_in_a_store_by_its_type()
    {
        Assert.True(RecordingScreen.IsScreensFile(RecordingScreen.FileName));
        Assert.True(RecordingScreen.IsScreensFile(" scope baseline/DEEP CAPTURE SCREENS.json"));
        Assert.False(RecordingScreen.IsScreensFile("Scope baseline/other.json"));
        Assert.False(RecordingScreen.IsScreensFile(DataTreeLayout.BoardFileName));

        // In a store a file is its checksum and its type alone - and the only .json a row names is this one.
        Assert.True(RecordingScreen.IsScreensFilePath(Path.Combine("Files", "ab", new string('a', 64) + ".json")));
        Assert.False(RecordingScreen.IsScreensFilePath("Scope baseline/U8_12.crtrec"));
        Assert.False(RecordingScreen.IsScreensFilePath(null));
    }

    // ------------------------------------------------------------------ Its columns

    // Each column holds the least and the most of the line across it - between two points too, so a steep edge fills every row it
    // crosses - and a column the points never reach has none.
    [Fact]
    public void Each_column_holds_the_least_and_the_most_of_the_line_across_it()
    {
        byte[] codes = [10, 10, 10, 10, 200, 200, 200, 200];

        // One point a second from 0 s; seven columns of two seconds from -3 s - the first and the last outside the points.
        (byte[] least, byte[] most) = RecordingScreen.ColumnsOf(codes, firstPointSeconds: 0, secondsPerPoint: 1, leftSeconds: -3, secondsPerColumn: 2, columns: 7);

        Assert.True(least[0] > most[0]);
        Assert.Equal((10, 10), (least[1], most[1]));
        Assert.Equal((10, 10), (least[2], most[2]));
        Assert.Equal((10, 200), (least[3], most[3]));
        Assert.Equal((200, 200), (least[4], most[4]));
        Assert.Equal((200, 200), (least[5], most[5]));
        Assert.True(least[6] > most[6]);

        // A column between two points - zoomed in on the edge - holds the line across it: from 3.25 s to 3.75 s it rises 57.5 to
        // 152.5, so the rows 57 to 153 (a code's row is whole, the line's widest).
        (byte[] edgeLeast, byte[] edgeMost) = RecordingScreen.ColumnsOf(codes, 0, 1, leftSeconds: 3.25, secondsPerColumn: 0.5, columns: 1);
        Assert.Equal((57, 153), (edgeLeast[0], edgeMost[0]));
    }

    // ------------------------------------------------------------------ The rows naming it

    // A deep capture of U8's `pin`, naming the board's screens or `screen`.
    private static ComponentImageEntry Baseline(string view = "", string pin = "12", string screen = RecordingScreen.FileName, string recording = Recording) => new()
    {
        BoardLabel = "U8", Pin = pin, Name = "/RAS", Recording = recording, ThumbnailView = view, TimeDiv = "200us", VoltsDiv = "1V",
        TriggerLevelVolts = "1.5V", RecordingScreen = screen,
    };

    // A view or a recording changed leaves the row naming the file - its screen of them is looked for there, and made at the next
    // Submit - but a row with no recording names none.
    [Fact]
    public void A_row_names_the_file_while_it_has_a_recording()
    {
        ComponentImageEntry row = Baseline();

        Assert.Equal(RecordingScreen.FileName, row.WithExpectedReading("High").RecordingScreen);
        Assert.Equal(RecordingScreen.FileName, row.WithBoardLabel("U9").RecordingScreen);
        Assert.Equal(RecordingScreen.FileName, row.WithThumbnailView("tdiv=0.0005").RecordingScreen);
        Assert.Equal(RecordingScreen.FileName, row.WithRecording("Scope baseline/U8_12_RAS_again.crtrec").RecordingScreen);

        Assert.Empty(row.WithRecording(string.Empty).RecordingScreen);
        Assert.Empty(row.WithCapture("Scope baseline/U8_12.png", "200us", "1V", "1.5V").RecordingScreen);
        Assert.Empty(row.WithRecordingScreen(string.Empty).RecordingScreen);
    }

    [Fact]
    public void The_file_is_cited_by_the_board_as_its_rows_name_it()
    {
        BoardData board = new() { ComponentImages = [Baseline(), Baseline(pin: "13", recording: "Scope baseline/U8_13.crtrec")] };

        Assert.Contains(RecordingScreen.FileName, DraftFiles.CitedNames(board));
        Assert.Contains(RecordingScreen.FileName, SubmissionManifestBuilder.CollectReferencedFiles(board));
    }

    // ------------------------------------------------------------------ The checks and what the contributor did

    private static BoardCheckRows Rows(params ComponentImageEntry[] images) =>
        new([], [new ComponentEntry { BoardLabel = "U8", Category = "IC" }], images, [], [], [], [], []);

    [Fact]
    public void Another_file_named_as_the_screens_or_the_screens_named_elsewhere_is_an_error()
    {
        foreach (BoardCheckScope scope in Enum.GetValues<BoardCheckScope>())
        {
            IReadOnlyList<BoardDataProblem> notIt = BoardDataChecks.Check(Rows(Baseline(screen: "Scope baseline/U8_12.json")), null, scope);
            Assert.Contains(notIt, problem => problem is { Code: "recording.type", Level: BoardProblemLevel.Error, Column: BoardWorkbookSchema.ColRecordingScreen });

            IReadOnlyList<BoardDataProblem> elsewhere = BoardDataChecks.Check(
                Rows(new ComponentImageEntry { BoardLabel = "U8", File = RecordingScreen.FileName }), null, scope);
            Assert.Contains(elsewhere, problem => problem is { Code: "recording.elsewhere", Level: BoardProblemLevel.Error });

            Assert.DoesNotContain(
                BoardDataChecks.Check(Rows(Baseline()), new SuppliedFileLookup([Recording, RecordingScreen.FileName]), scope),
                problem => problem.Column == BoardWorkbookSchema.ColRecordingScreen);
        }
    }

    // ###########################################################################################
    // NO CHANGE OF ITS OWN: the file named, or no longer named, changes no row in the count of changes, in the table or in the
    // maintainer's summary - what it is made from changing is the change.
    // ###########################################################################################
    [Fact]
    public void The_file_named_or_no_longer_named_is_no_change()
    {
        var without = new BoardData
        {
            Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC" }],
            ComponentImages = [Baseline(screen: string.Empty)],
        };
        BoardData with = without.WithComponentSections(componentImages: [Baseline()]);

        Assert.Equal(0, BoardDataDiffer.CountChanges(without, with));
        Assert.Equal(0, ReviewSummary.Compare(without, with).TotalChanges);
        Assert.Equal(0, BoardTableDocument.Create(without, with).Sheets.Sum(sheet => sheet.Rows.Count(row => row.State != BoardTableRowState.Unchanged)));
    }

    private static Dictionary<string, BoardDocument.StoredFileRow> Listed(char sha, params string[] names) =>
        names.ToDictionary(name => name, name => new BoardDocument.StoredFileRow { Name = name, Sha256 = new string(sha, 64), Size = 9 }, StringComparer.OrdinalIgnoreCase);

    // ###########################################################################################
    // *** EVERY COMPONENT'S CAPTURES ARE IN THE ONE FILE ***: made anew it is no file of one component - "Undo changes to [U8]" puts it
    // not back from under the others - and "Review changes" says nothing of it: CRT makes it, nobody's work.
    // ###########################################################################################
    [Fact]
    public void The_file_made_anew_is_no_component_s_change_and_nothing_review_changes_says()
    {
        var board = new BoardData
        {
            Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC" }],
            ComponentImages = [Baseline()],
        };

        Assert.Equal(
            [Recording],
            ComponentRevert.ReplacedFiles(board, board, "U8", Listed('a', Recording, RecordingScreen.FileName), Listed('b', Recording, RecordingScreen.FileName)));
        Assert.Empty(ComponentRevert.ReplacedFiles(board, board, "U8", Listed('a', RecordingScreen.FileName), Listed('b', RecordingScreen.FileName)));

        var content = new BoardContent(board, [], []);
        DraftChangeSummary summary = DraftChangeSummary.Build(content, content, Listed('a', RecordingScreen.FileName), Listed('b', RecordingScreen.FileName));

        Assert.DoesNotContain(summary.Groups.SelectMany(group => group.Lines), line => line.Contains("Deep capture screens", StringComparison.Ordinal));
    }
}
