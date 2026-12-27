using Avalonia;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// A baseline's picture drawn from its recording (RecordingTrace, RecordingStill, RecordingPicture): the capture comes back from
// its file as it was, and is drawn as the oscilloscope's screen - opaque, its trace where its volts are, the file picked by the
// owner's rule.
public sealed class RecordingStillTests : IDisposable
{
    private readonly TempWorkspace thisWorkspace = new();

    public void Dispose() => this.thisWorkspace.Dispose();

    // A square wave of 0 V and 3 V, each half 1,000 points of 1 ns - 1 us/div, 1 V/div, 0 V in the middle, triggered at 1.5 V.
    internal static DeepTrace Square(int count = 100_000)
    {
        var codes = new byte[count];
        for (int i = 0; i < count; i++)
        {
            codes[i] = (byte)(i % 2000 < 1000 ? 100 : 175);
        }

        var preamble = new WaveformPreamble(count, 1e-9, -count / 2 * 1e-9, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "TD", [channel]);
        return new DeepTrace(codes, preamble, settings, channel, 1_400_000, 14);
    }

    // As captured and as read again: the points, when they were measured, what they are in volts, and how it was set.
    [Fact]
    public void A_capture_comes_back_from_its_file_as_it_was()
    {
        DeepTrace captured = Square();
        string path = this.thisWorkspace.WriteFile("a.crtrec", string.Empty);
        File.WriteAllBytes(path, RecordingTrace.Write(captured));

        DeepTrace read = RecordingTrace.ReadFile(path, out _)!;

        Assert.Equal(captured.Codes, read.Codes);
        Assert.Equal(captured.SecondsAt(0), read.SecondsAt(0), 15);
        Assert.Equal(captured.SecondsAt(99_999), read.SecondsAt(99_999), 15);
        Assert.Equal(captured.VoltsOf(175), read.VoltsOf(175), 9);
        Assert.Equal((1_400_000L, 14), (read.MemoryPoints, read.ScreenDivisions));
        Assert.Equal(ReplayView.Of(captured), ReplayView.Of(read));
        Assert.Equal(("POS", "DC", 0.0), (read.Settings.TriggerSlope, read.Channel.Coupling, read.Channel.Offset));
        Assert.Equal(1e9, read.SampleRate, 3);

        // Drawn and replayed the same, then.
        PixelSize size = RecordingStill.SizeFor(300);
        Assert.Equal(RecordingStill.Draw(captured, size), RecordingStill.Draw(read, size));
    }

    // The real oscilloscope's scale - a reference and an origin of its own, the trigger somewhere in the memory.
    [Fact]
    public void A_capture_with_the_oscilloscopes_own_scale_comes_back_too()
    {
        WaveformPreamble preamble = WaveformPreamble.TryParse("0,2,5000,1,5e-10,-3.5e-06,0,4e-02,-76,127")!;
        DeepTrace captured = DeepTraceTests.Trace(new byte[5000], preamble);

        DeepTrace read = RecordingTrace.Read(RecordingTrace.Write(captured), out _)!;

        Assert.Equal(captured.VoltsOf(0), read.VoltsOf(0), 9);
        Assert.Equal(captured.SecondsAt(1234), read.SecondsAt(1234), 15);
        Assert.Equal(captured.IndexAt(0), read.IndexAt(0));
    }

    [Fact]
    public void What_is_no_recording_is_not_read_and_says_why()
    {
        string picture = this.thisWorkspace.WriteFile("a.png", "a picture");
        string broken = this.thisWorkspace.WriteFile("b.crtrec", "no recording");

        Assert.Null(RecordingTrace.ReadFile(picture, out _));
        Assert.Null(RecordingTrace.ReadFile(Path.Combine(this.thisWorkspace.Root, "gone.crtrec"), out _));
        Assert.Null(RecordingTrace.ReadFile(null, out _));
        Assert.Null(RecordingTrace.ReadFile(broken, out string reason));
        Assert.NotEmpty(reason);
    }

    private static int RowsOf(int[] pixels, PixelSize size, Func<int, bool> isIt) =>
        Enumerable.Range(0, size.Height).Count(row => Enumerable.Range(0, size.Width).Any(column => isIt(pixels[row * size.Width + column])));

    // Bright as the trace's own color.
    private static bool IsTrace(int pixel) => ((pixel >> 16) & 0xFF) > 150 && ((pixel >> 8) & 0xFF) > 120 && (pixel & 0xFF) < 80;

    // ###########################################################################################
    // Drawn at any size, every pixel opaque; its flat levels where 0 V and 3 V are - the middle of the screen, and three of its
    // eight divisions above - and nothing of the trace above the top level or below the bottom one.
    // ###########################################################################################
    [Theory]
    [InlineData(336)]
    [InlineData(1200)]
    public void The_trace_stands_where_its_volts_are(int width)
    {
        PixelSize size = RecordingStill.SizeFor(width);
        int[] pixels = RecordingStill.Draw(Square(), size);

        Assert.Equal(size.Width * size.Height, pixels.Length);
        Assert.All(pixels, pixel => Assert.Equal(0xFF, (pixel >> 24) & 0xFF));

        // The rows the trace fills nearly all across: its two levels. Its 0 V marker on the left is the same color.
        List<int> levels = Enumerable.Range(0, size.Height)
            .Where(row => Enumerable.Range(size.Width / 4, size.Width / 2).Count(column => IsTrace(pixels[row * size.Width + column])) > size.Width / 6)
            .ToList();
        int top = levels.Min();
        int bottom = levels.Max();
        double division = (bottom - top) / 3.0;

        Assert.InRange(division * 8, size.Height * 0.8, size.Height);
        Assert.InRange(bottom, size.Height * 0.45, size.Height * 0.58);
        Assert.InRange(RowsOf(pixels, size, IsTrace), bottom - top - 2, bottom - top + (size.Width / 30));
    }

    // ###########################################################################################
    // Drawn by the view its baseline's row says (owner request, 2026-12-02) - the very picture of a capture taken so; what is no view is as
    // captured.
    // ###########################################################################################
    [Fact]
    public void A_picture_is_drawn_by_the_view_its_row_says()
    {
        DeepTrace trace = Square();
        PixelSize size = RecordingStill.SizeFor(500);
        int[] captured = RecordingStill.Draw(trace, size);

        // 100 ns/div, 2 V/div, its 0 V a division lower, around the trigger at 4 us (the wave's period is 2 us), on a falling edge - and the
        // trigger in the middle, wherever the oscilloscope's own had been moved to.
        string view = new RecordingView(1e-7, 2, 1.5, 4e-6, -1, "falling").ToText();
        var channel = new VirtualScopeChannelSettings(1, 2, -2, "DC", trace.Preamble);
        var settings = new VirtualScopeSettings(1e-7, 5e-7, 1e9, "EDGE", "CHAN1", 1.5, "NEG", "TD", [channel]);
        var takenSo = new DeepTrace(trace.Codes, trace.Preamble, settings, channel, trace.MemoryPoints, 14);

        Assert.Equal(RecordingStill.Draw(takenSo, size), RecordingStill.Draw(trace, size, view));
        Assert.NotEqual(captured, RecordingStill.Draw(trace, size, view));
        Assert.Equal(captured, RecordingStill.Draw(trace, size, "zoomed in"));
        Assert.Equal(captured, RecordingStill.Draw(trace, size, ReplayView.Of(trace).PictureOf(trace, 0)));
    }

    // ###########################################################################################
    // Drawn large it has the values along its axes (owner request, 2026-12-02) - letters left of its grid and under it - and on a thumbnail,
    // where nobody could read them, none.
    // ###########################################################################################
    [Theory]
    [InlineData(1400, true)]
    [InlineData(500, true)]
    [InlineData(336, false)]
    public void A_large_picture_has_the_values_along_its_axes(int width, bool has)
    {
        PixelSize size = RecordingStill.SizeFor(width);
        int[] pixels = RecordingStill.Draw(Square(), size);

        // Gray of the letters, no line of the grid: those are darker.
        static bool IsLetter(int pixel) => (pixel & 0xFF) > 175 && ((pixel >> 16) & 0xFF) > 165;

        bool below = Enumerable.Range(size.Width * (size.Height - (size.Height / 8)), size.Width * (size.Height / 8)).Any(i => IsLetter(pixels[i]));
        bool left = Enumerable.Range(0, size.Height).Any(row => Enumerable.Range(0, size.Width / 20).Any(column => IsLetter(pixels[(row * size.Width) + column])));

        Assert.Equal((has, has), (below, left));
    }

    // Its axis across is 0 V (owner request, 2026-12-02), wherever that stands: moved two divisions down, the line goes with it - and off the
    // screen there is none.
    [Theory]
    [InlineData(0, 0.5)]
    [InlineData(-2, 0.75)]
    [InlineData(-9, null)]
    public void Its_axis_across_is_0_V(double zeroDivisions, double? down)
    {
        PixelSize size = RecordingStill.SizeFor(336);
        DeepTrace trace = Square();
        int[] pixels = RecordingStill.Draw(trace, size, (ReplayView.Of(trace) with { ZeroDivisions = zeroDivisions }).PictureOf(trace, 0));

        // The rows of the axis' color nearly all across: the grid's two edges, and 0 V.
        static bool IsAxis(int pixel) => (uint)pixel == ScopeScreenColors.Axis;
        List<int> rows = Enumerable.Range(0, size.Height)
            .Where(row => Enumerable.Range(0, size.Width).Count(column => IsAxis(pixels[(row * size.Width) + column])) > size.Width / 4)
            .ToList();

        Assert.Equal(down is null ? 2 : 3, rows.Count);

        if (down is double where)
        {
            Assert.Equal(where, (rows[1] - rows[0]) / (double)(rows[2] - rows[0]), 1);
        }
    }

    // Whatever a hand-typed view says, a picture comes of it.
    [Theory]
    [InlineData("timeDiv=1E-13; voltsDiv=1E-06; zero=100; triggerAt=100000")]
    [InlineData("timeDiv=10000; voltsDiv=1000000; zero=-100; trigger=-1000000; triggerAt=-100000; edge=either")]
    public void A_view_at_its_limits_is_drawn_too(string view)
    {
        Assert.NotNull(RecordingView.TryRead(view));
        Assert.NotEmpty(RecordingStill.Draw(Square(), RecordingStill.SizeFor(300), view));
    }

    // A pin at one level - nothing triggers: its one trace is drawn, not nothing.
    [Fact]
    public void A_pin_that_never_triggers_is_drawn_too()
    {
        var preamble = new WaveformPreamble(50_000, 1e-9, -25e-6, 0, 0.04, 100, 0);
        var channel = new VirtualScopeChannelSettings(1, 1, 0, "DC", preamble);
        var settings = new VirtualScopeSettings(1e-6, 0, 1e9, "EDGE", "CHAN1", 1.5, "POS", "AUTO", [channel]);
        var steady = new DeepTrace(Enumerable.Repeat((byte)150, 50_000).ToArray(), preamble, settings, channel, 50_000, 14);
        PixelSize size = RecordingStill.SizeFor(400);

        Assert.Contains(RecordingStill.Draw(steady, size), IsTrace);
    }

    [Theory]
    [InlineData(1, 32)]
    [InlineData(800, 800)]
    [InlineData(100_000, 2400)]
    public void A_size_no_picture_is_drawn_at_is_held_in(int asked, int width) =>
        Assert.Equal(width, RecordingStill.SizeFor(asked).Width);

    // ###########################################################################################
    // Owner decision, 2026-12-01: the recording drawn where it is on this computer, else the image, if any.
    // ###########################################################################################
    [Theory]
    [InlineData("a.png", "a.crtrec", "a.png,a.crtrec", "a.crtrec")]
    [InlineData("a.png", "a.crtrec", "a.png", "a.png")]
    [InlineData("a.png", "", "a.png", "a.png")]
    [InlineData("", "a.crtrec", "a.crtrec", "a.crtrec")]
    [InlineData("", "a.crtrec", "", null)]
    [InlineData(" ", " ", "a.png", null)]
    public void The_picture_is_the_recordings_where_it_is_here_else_the_image(string file, string recording, string here, string? picture)
    {
        string[] found = here.Split(',');

        Assert.Equal(picture, RecordingPicture.PathOf(
            new ComponentImageEntry { File = file, Recording = recording },
            name => found.Contains(name) ? name : null));
    }
}
