using Avalonia;
using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// The soft halo of a trace (TraceGlow): brightest beside the line, gone further away, and never so bright that the line itself is lost in it.
public sealed class TraceGlowTests
{
    private const int Columns = 200;
    private const int Rows = 100;

    // A level line on row 50.
    private static ColumnSpan[] Level() => Enumerable.Repeat(new ColumnSpan(50, 50), Columns).ToArray();

    private static float[] Of(ColumnSpan[] spans, int rows = Rows, int thick = 1, double size = 1) => new TraceGlow().Of(spans, rows, thick, size).ToArray();

    private static float At(float[] glow, int column, int row) => glow[(row * Columns) + column];

    [Fact]
    public void It_is_softer_the_further_from_the_line()
    {
        float[] glow = Of(Level());

        Assert.Equal(Columns * Rows, glow.Length);
        Assert.InRange(At(glow, 100, 50), 0.12, 0.22);

        for (int row = 50; row < 70; row++)
        {
            Assert.True(At(glow, 100, row) >= At(glow, 100, row + 1));
        }

        // As much above as below, and nothing far away.
        Assert.Equal(At(glow, 100, 44), At(glow, 100, 56), 4);
        Assert.True(At(glow, 100, 56) < At(glow, 100, 50) / 1.5);
        Assert.Equal(0, At(glow, 100, 90), 6);
    }

    // Smaller on a small picture.
    [Fact]
    public void A_small_picture_has_a_small_halo()
    {
        float[] large = Of(Level());
        float[] small = Of(Level(), size: 0.3);

        Assert.True(At(small, 100, 58) < At(large, 100, 58) / 4);
        Assert.InRange(At(small, 100, 50), 0.12, 0.22);
    }

    // Filled from top to bottom, as a clock zoomed far out: brighter, but less than half the trace's own color.
    [Fact]
    public void A_dense_trace_is_never_all_halo()
    {
        float[] glow = Of(Enumerable.Repeat(new ColumnSpan(20, 80), Columns).ToArray(), thick: 2);

        Assert.All(glow, share => Assert.InRange(share, 0, 0.4));
        Assert.True(At(glow, 100, 50) > 0.3);
    }

    // Where the trace is not, there is none; and no trace at all is no halo.
    [Fact]
    public void No_trace_has_no_halo()
    {
        ColumnSpan[] spans = Level();
        Array.Fill(spans, ColumnSpan.None, 100, 100);

        Assert.Equal(0, At(Of(spans), 180, 50), 6);
        Assert.All(Of(Enumerable.Repeat(ColumnSpan.None, Columns).ToArray()), share => Assert.Equal(0, share));
        Assert.Empty(Of([]));
        Assert.Empty(Of(Level(), rows: 0));
    }

    // One frame after another is worked out in the same room: nothing of the one before is left in it, whatever their sizes.
    [Fact]
    public void A_frame_leaves_nothing_in_the_next()
    {
        var glow = new TraceGlow();
        glow.Of(Enumerable.Repeat(new ColumnSpan(0, 119), 300).ToArray(), 120, 2, 1);

        Assert.Equal(Of(Level()), glow.Of(Level(), Rows, 1, 1).ToArray());
    }

    // A line's rows, column by column: each with all it runs through there, off the screen held at its edge, broken where it is broken.
    [Fact]
    public void A_line_takes_the_rows_it_runs_through()
    {
        Assert.Equal(
            [new ColumnSpan(2, 2), new ColumnSpan(2, 2), new ColumnSpan(2, 9), new ColumnSpan(9, 9)],
            TraceGlow.SpansOf([new Point(0, 2), new Point(2.5, 2), new Point(2.5, 9), new Point(3.5, 9)], 4, 20));

        // Sloping: each column from where it comes in to where it goes out.
        Assert.Equal(
            [new ColumnSpan(0, 5), new ColumnSpan(5, 10), ColumnSpan.None],
            TraceGlow.SpansOf([new Point(0, 0), new Point(1.999, 10)], 3, 20));

        // Backwards is the same line.
        Assert.Equal(TraceGlow.SpansOf([new Point(0, 0), new Point(1.9, 10)], 3, 20), TraceGlow.SpansOf([new Point(1.9, 10), new Point(0, 0)], 3, 20));

        Assert.Equal(
            [new ColumnSpan(0, 0), new ColumnSpan(0, 0)],
            TraceGlow.SpansOf([new Point(-50, -8), new Point(90, -8)], 2, 20));
        Assert.Equal(
            [new ColumnSpan(3, 3), ColumnSpan.None, ColumnSpan.None, new ColumnSpan(4, 4)],
            TraceGlow.SpansOf([new Point(0, 3), new Point(0.9, 3), new Point(double.NaN, 0), new Point(3, 4), new Point(3.5, 4)], 4, 20));
        Assert.Empty(TraceGlow.SpansOf([], 0, 20));
        Assert.Equal([ColumnSpan.None], TraceGlow.SpansOf([new Point(0, 3), new Point(0.9, 3)], 1, 0));
    }
}
