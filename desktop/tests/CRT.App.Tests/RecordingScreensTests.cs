using Avalonia;
using CRT;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// ###########################################################################################
// THE BOARD'S DEEP CAPTURE SCREENS, MADE AND SHOWN (RecordingScreens; owner requests, 2026-12-08: "make the data used for the baseline
// image as a hard requirement to download? Then it will always have at least a static image and how the graph/measurement looks like",
// then "one JSON file per board for these deep captures without the full data"): a capture's screen, made from its recording, draws the
// very picture its recording draws - its settings and its readings with it - so a deep capture whose recording is not on this computer is
// still seen as it looks; found in the board's file by its recording and view; picked as a baseline's picture between its recording and
// its image; and named by a draft's baselines before Submit while the file holds theirs.
// ###########################################################################################
public sealed class RecordingScreensTests : IDisposable
{
    private const string Recording = "Scope baseline/U8_12.crtrec";

    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    // How many of two pictures' pixels differ - the picture from the screen is of two points a column, so a pixel at an edge may.
    private static double ShareDiffering(int[] one, int[] other)
    {
        Assert.Equal(one.Length, other.Length);
        return one.Zip(other).Count(pair => pair.First != pair.Second) / (double)one.Length;
    }

    // The screen of `trace` by `view` as the board's file holds it: written and read back.
    private static RecordingScreens.Read ReadBack(DeepTrace trace, string view)
    {
        byte[] file = RecordingScreen.Write([RecordingScreens.Make(trace, Recording, view)]);
        Assert.True(RecordingScreen.TryRead(file, out IReadOnlyList<RecordingScreenEntry> entries, out string reason), reason);

        RecordingScreens.Read? screen = RecordingScreens.Of(RecordingScreen.Find(entries, Recording, view)!, out reason);
        Assert.True(screen is not null, reason);
        return screen;
    }

    // The board's file at `name` in the workspace, holding the screens of `views` of the recording - its path.
    private string ScreensFile(string name, params string[] views)
    {
        string path = Path.Combine(this.thisWorkspace.Root, name);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllBytes(path, RecordingScreen.Write(views.Select(view => RecordingScreens.Make(RecordingStillTests.Square(), Recording, view))));
        return path;
    }

    // ###########################################################################################
    // DRAWN FROM ITS SCREEN AS FROM ITS RECORDING: as captured, and by a view zoomed in and moved - the screen's own settings and the trace
    // where the recording's picture has it.
    // ###########################################################################################
    [Theory]
    [InlineData(300)]
    [InlineData(600)]
    public void Its_screen_draws_the_picture_its_recording_draws(int width)
    {
        DeepTrace trace = RecordingStillTests.Square();
        string zoomed = new RecordingView(5e-7, 1, 1.5, 0, 0, TimeOffset: 1e-6).ToText();

        foreach (string view in new[] { string.Empty, zoomed })
        {
            RecordingScreens.Read screen = ReadBack(trace, view);

            PixelSize size = RecordingStill.SizeFor(width);
            double differing = ShareDiffering(RecordingStill.Draw(trace, size, view), RecordingStill.Draw(screen.Trace, size, screen.View));

            Assert.True(differing < 0.01, $"{differing:P2} of the pixels differ, drawn {width} wide by [{view}]");

            // Its settings are the view's.
            (ReplayView fromRecording, _) = ReplayView.OfPicture(trace, view);
            (ReplayView fromScreen, _) = ReplayView.OfPicture(screen.Trace, screen.View);

            Assert.Equal(fromRecording.SecondsPerDivision, fromScreen.SecondsPerDivision, 12);
            Assert.Equal(fromRecording.VoltsPerDivision, fromScreen.VoltsPerDivision, 12);
            Assert.Equal(fromRecording.TriggerLevel, fromScreen.TriggerLevel);
            Assert.Equal(fromRecording.TriggerSlope, fromScreen.TriggerSlope);
            Assert.Equal(fromRecording.OffsetFor(trace.Channel), fromScreen.OffsetFor(screen.Trace.Channel), 9);
        }
    }

    // ###########################################################################################
    // WHAT IT READS IS WHAT THE REPLAY READS: the points on the screen measured, and a clock's frequency and duty cycle the whole
    // recording's - never worked out again from the two points a column it keeps.
    // ###########################################################################################
    [Fact]
    public void Its_readings_are_the_recordings_as_a_replay_says_them()
    {
        DeepTrace trace = RecordingStillTests.Square();
        RecordingScreens.Read screen = ReadBack(trace, string.Empty);

        (ReplayView view, double moment) = ReplayView.OfPicture(trace, string.Empty);
        double half = view.SecondsPerDivision * trace.ScreenDivisions / 2;
        TraceMeasurements measured = trace.MeasureBetween(trace.IndexAt(moment - half), trace.IndexAt(moment + half) + 1, 200_000)!;
        var replay = new DeepReplay(trace);

        TraceMeasurements read = screen.Measured!;

        Assert.Equal(measured.Maximum, read.Maximum, 9);
        Assert.Equal(measured.Minimum, read.Minimum, 9);
        Assert.Equal(measured.Average, read.Average, 9);
        Assert.Equal(replay.Frequency!.Value, read.Frequency!.Value, 6);
        Assert.Equal(replay.Duty!.Value, read.Duty!.Value, 6);
    }

    // A steady level measures no frequency, and reads none.
    [Fact]
    public void A_steady_level_reads_no_frequency()
    {
        DeepTrace flat = DeepTraceTests.Trace(Enumerable.Repeat((byte)150, 50_000).ToArray(), WaveformPreamble.TryParse("0,2,50000,1,1e-9,-2.5e-05,0,4e-02,100,0")!);

        Assert.Null(ReadBack(flat, string.Empty).Measured?.Frequency);
    }

    // ###########################################################################################
    // A CAPTURE'S SCREEN IS FOUND IN THE BOARD'S FILE BY ITS RECORDING AND VIEW - another view has none there until the file is made
    // again - and what is no such file is not read, and says why.
    // ###########################################################################################
    [Fact]
    public void A_screen_is_found_in_the_boards_file_by_its_recording_and_view()
    {
        string zoomed = new RecordingView(5e-7, 1, 1.5, 0, 0).ToText();
        string screens = this.ScreensFile("screens.json", string.Empty);

        Assert.NotNull(RecordingScreens.Find(screens, Recording, string.Empty, out string reason));
        Assert.Empty(reason);
        Assert.True(RecordingScreens.Holds(screens, "scope baseline/u8_12.CRTREC", " "));

        Assert.Null(RecordingScreens.Find(screens, Recording, zoomed, out reason));
        Assert.Contains(Recording, reason, StringComparison.Ordinal);
        Assert.False(RecordingScreens.Holds(screens, "Scope baseline/U8_13.crtrec", string.Empty));

        Assert.Null(RecordingScreens.ReadFile(this.thisWorkspace.WriteFile("a.json", "{ not screens"), out reason));
        Assert.NotEmpty(reason);
        Assert.Null(RecordingScreens.ReadFile(Path.Combine(this.thisWorkspace.Root, "gone.json"), out _));
        Assert.Null(RecordingScreens.ReadFile(null, out _));
    }

    // Read once while it stays as it was - its stamp settled (StampSettling: a stamp a moment old tells no files apart) - and again
    // once it is another file there.
    [Fact]
    public void The_boards_file_is_read_again_once_it_changed()
    {
        string zoomed = new RecordingView(5e-7, 1, 1.5, 0, 0).ToText();
        string screens = this.ScreensFile("again.json", string.Empty);
        File.SetLastWriteTimeUtc(screens, DateTime.UtcNow.AddMinutes(-1));

        IReadOnlyList<RecordingScreenEntry> first = RecordingScreens.ReadFile(screens, out _)!;
        Assert.Same(first, RecordingScreens.ReadFile(screens, out _));

        this.ScreensFile("again.json", string.Empty, zoomed);
        File.SetLastWriteTimeUtc(screens, DateTime.UtcNow.AddMinutes(1));

        Assert.Equal(2, RecordingScreens.ReadFile(screens, out _)!.Count);
        Assert.True(RecordingScreens.Holds(screens, Recording, zoomed));
    }

    // ###########################################################################################
    // A BASELINE'S PICTURE: its recording where that is on this computer, else its screen in the board's file - only while the file holds
    // it - else its image; and a screen only beside a recording, which it is a screen of.
    // ###########################################################################################
    [Fact]
    public void A_baselines_picture_is_its_recording_then_its_screen_then_its_image()
    {
        string zoomed = new RecordingView(5e-7, 1, 1.5, 0, 0).ToText();
        const string image = "Scope baseline/U8_12.png";
        string screens = this.ScreensFile("Files/ab/" + new string('a', 64) + ".json", string.Empty);

        string? Here(string name, params string[] present) =>
            !present.Contains(name) ? null : RecordingScreen.IsScreensFile(name) ? screens : "/data/" + name;

        Assert.Equal("/data/" + Recording, RecordingPicture.PathOf(image, Recording, name => Here(name, Recording, RecordingScreen.FileName, image), RecordingScreen.FileName));
        Assert.Equal(screens, RecordingPicture.PathOf(image, Recording, name => Here(name, RecordingScreen.FileName, image), RecordingScreen.FileName));
        Assert.Equal("/data/" + image, RecordingPicture.PathOf(image, Recording, name => Here(name, image), RecordingScreen.FileName));
        Assert.Equal("/data/" + image, RecordingPicture.PathOf(image, string.Empty, name => Here(name, RecordingScreen.FileName, image), RecordingScreen.FileName));
        Assert.Null(RecordingPicture.PathOf(string.Empty, Recording, name => Here(name, image), RecordingScreen.FileName));

        // A view the file holds no screen of: its image.
        Assert.Equal("/data/" + image, RecordingPicture.PathOf(image, Recording, name => Here(name, RecordingScreen.FileName, image), RecordingScreen.FileName, zoomed));

        Assert.True(RecordingPicture.IsDrawn(screens));
        Assert.True(RecordingPicture.IsDrawn(Recording));
        Assert.False(RecordingPicture.IsDrawn(image));
    }

    // ###########################################################################################
    // BEFORE SUBMIT: every baseline with a recording names the board's file while it holds the screen of its recording and view - one
    // for every row of both - and names nothing while it does not; a board where none changes is the very board.
    // ###########################################################################################
    [Fact]
    public void A_drafts_baselines_name_the_file_while_it_holds_theirs()
    {
        string zoomed = new RecordingView(5e-7, 1, 1.5, 0, 0).ToText();

        var board = new BoardData
        {
            ComponentImages =
            [
                new ComponentImageEntry { BoardLabel = "U8", Pin = "12", Recording = Recording },
                new ComponentImageEntry { BoardLabel = "U8", Region = "NTSC", Pin = "12", Recording = Recording },
                new ComponentImageEntry { BoardLabel = "U8", Pin = "12", Recording = Recording, ThumbnailView = zoomed, RecordingScreen = RecordingScreen.FileName },
                new ComponentImageEntry { BoardLabel = "U8", Pin = "13", Recording = "Scope baseline/U8_13.crtrec", RecordingScreen = RecordingScreen.FileName },
                new ComponentImageEntry { BoardLabel = "U8", Pin = "3", File = "Scope baseline/U8_3.png" },
            ],
        };

        var holds = new HashSet<string>(StringComparer.Ordinal)
        {
            RecordingScreen.KeyOf(Recording, string.Empty),
            RecordingScreen.KeyOf("Scope baseline/U8_13.crtrec", string.Empty),
        };

        BoardData named = TabDrafts.WithScreens(board, holds.Contains);

        Assert.Equal(
            [RecordingScreen.FileName, RecordingScreen.FileName, string.Empty, RecordingScreen.FileName, string.Empty],
            named.ComponentImages.Select(row => row.RecordingScreen));

        Assert.Same(named, TabDrafts.WithScreens(named, holds.Contains));
        Assert.Same(board.ComponentImages[4], named.ComponentImages[4]);
    }

    // ###########################################################################################
    // The board's file read is kept only by a stamp that tells files apart - a SETTLED one (StampSettling; code review loop, 2026-12-09):
    // written again with the same length inside one clock tick, as the draft's copy can be before Submit, it was answered from the read
    // before, and held a screen it no longer had.
    // ###########################################################################################
    [Fact]
    public void A_file_written_again_under_the_same_stamp_is_read_again()
    {
        DeepTrace trace = RecordingStillTests.Square();
        string path = Path.Combine(this.thisWorkspace.Root, "Deep capture screens.json");
        File.WriteAllBytes(path, RecordingScreen.Write([RecordingScreens.Make(trace, "Scope baseline/U8_12.crtrec", string.Empty)]));
        DateTime stamp = File.GetLastWriteTimeUtc(path);

        Assert.True(RecordingScreens.Holds(path, "Scope baseline/U8_12.crtrec", string.Empty));

        byte[] other = RecordingScreen.Write([RecordingScreens.Make(trace, "Scope baseline/U8_13.crtrec", string.Empty)]);
        Assert.Equal(new FileInfo(path).Length, other.Length);
        File.WriteAllBytes(path, other);
        File.SetLastWriteTimeUtc(path, stamp);

        Assert.True(RecordingScreens.Holds(path, "Scope baseline/U8_13.crtrec", string.Empty));
        Assert.False(RecordingScreens.Holds(path, "Scope baseline/U8_12.crtrec", string.Empty));
    }
}
