using Handlers.Oscilloscope;

namespace ClassicRepairToolbox.Tests;

// Where a deep capture's line runs column by column (DeepTraceColumns) - rows here are codes as they are, 0 at the top:
// `row = code`.
public sealed class DeepTraceColumnsTests
{
    // 10 points 1 s apart from 0 s.
    private static readonly WaveformPreamble TenPoints = WaveformPreamble.TryParse("0,2,10,1,1,0,0,4e-02,-76,127")!;

    private static double SameRow(double code) => code;

    // Two points a column: each column from the least to the most of its points and of the line at its edges.
    [Fact]
    public void A_column_runs_from_the_least_to_the_most_of_its_points_and_its_edges()
    {
        DeepTrace trace = DeepTraceTests.Trace([10, 10, 10, 50, 50, 20, 20, 20, 20, 20], TenPoints);

        ColumnSpan[] spans = DeepTraceColumns.Of(trace, 0, 2, 5, 100, DeepTraceColumnsTests.SameRow);

        Assert.Equal(new ColumnSpan(10, 10), spans[0]);
        Assert.Equal(new ColumnSpan(10, 50), spans[1]);
        Assert.Equal(new ColumnSpan(20, 50), spans[2]);
        Assert.Equal(new ColumnSpan(20, 20), spans[3]);
        Assert.Equal(new ColumnSpan(20, 20), spans[4]);
    }

    // Zoomed in, a column between two points takes the line between them - so a steep edge leaves no gap.
    [Fact]
    public void Zoomed_in_a_column_takes_the_line_between_the_points()
    {
        DeepTrace trace = DeepTraceTests.Trace([0, 100, 100, 100, 100, 100, 100, 100, 100, 100], TenPoints);

        ColumnSpan[] spans = DeepTraceColumns.Of(trace, 0, 0.25, 4, 200, DeepTraceColumnsTests.SameRow);

        Assert.Equal(new ColumnSpan(0, 25), spans[0]);
        Assert.Equal(new ColumnSpan(25, 50), spans[1]);
        Assert.Equal(new ColumnSpan(50, 75), spans[2]);
        Assert.Equal(new ColumnSpan(75, 100), spans[3]);
    }

    // Outside the trace a column has none - the one whose edge is the trace's first point has that point; a line off the
    // screen keeps to its edge row, a column reaching off it runs to that row.
    [Fact]
    public void Outside_the_trace_none_and_off_the_screen_its_edge()
    {
        DeepTrace trace = DeepTraceTests.Trace([10, 10, 10, 10, 10, 200, 200, 200, 200, 200], TenPoints);

        ColumnSpan[] spans = DeepTraceColumns.Of(trace, -4, 2, 8, 100, DeepTraceColumnsTests.SameRow);

        Assert.True(spans[0].IsNone);
        Assert.Equal(new ColumnSpan(10, 10), spans[1]);
        Assert.Equal(new ColumnSpan(10, 10), spans[2]);
        Assert.Equal(new ColumnSpan(10, 99), spans[4]);
        Assert.Equal(new ColumnSpan(99, 99), spans[6]);
        Assert.True(spans[7].IsNone);
    }
}
