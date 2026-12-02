using System;

namespace Handlers.Oscilloscope
{
    // The rows a trace's line takes in one column of the screen, Top to Bottom both included - or none (Top -1).
    public readonly record struct ColumnSpan(short Top, short Bottom)
    {
        public static readonly ColumnSpan None = new(-1, -1);

        public bool IsNone => this.Top < 0;
    }

    // ###########################################################################################
    // WHERE A DEEP CAPTURE'S LINE RUNS, COLUMN BY COLUMN of a screen `columns` wide and `rows` high (RecordingStill):
    // in each column, from the least to the most of the points inside it and of the line at its two
    // edges, worked out between the points either side - so a steep edge fills every row it crosses, and, zoomed in to a few
    // points a screen, the line between them is there too. Columns share their edges, so the line runs on unbroken.
    // `rowOfCode` places a code on the screen's rows (0 at the top), as the screen draws it; a line off the screen keeps to
    // its edge row, as the line drawn alone does. A column outside the trace has none.
    // ###########################################################################################
    public static class DeepTraceColumns
    {
        public static ColumnSpan[] Of(DeepTrace trace, double leftSeconds, double secondsPerColumn, int columns, int rows, Func<double, double> rowOfCode)
        {
            var spans = new ColumnSpan[Math.Max(0, columns)];
            double origin = trace.Preamble.XOrigin;
            double increment = trace.Preamble.XIncrement;
            for (int column = 0; column < spans.Length; column++)
            {
                double from = (leftSeconds + column * secondsPerColumn - origin) / increment;
                double to = (leftSeconds + (column + 1) * secondsPerColumn - origin) / increment;
                double least = double.MaxValue;
                double most = double.MinValue;
                if (trace.TryMinMax((long)Math.Ceiling(from), (long)Math.Ceiling(to), out byte inLeast, out byte inMost))
                {
                    least = inLeast;
                    most = inMost;
                }

                if (DeepTraceColumns.CodeAt(trace, from) is double atFrom)
                {
                    least = Math.Min(least, atFrom);
                    most = Math.Max(most, atFrom);
                }

                if (DeepTraceColumns.CodeAt(trace, to) is double atTo)
                {
                    least = Math.Min(least, atTo);
                    most = Math.Max(most, atTo);
                }

                if (least > most)
                {
                    spans[column] = ColumnSpan.None;
                    continue;
                }

                double rowA = rowOfCode(least);
                double rowB = rowOfCode(most);
                spans[column] = new ColumnSpan(
                    DeepTraceColumns.RowIn(Math.Min(rowA, rowB), rows),
                    DeepTraceColumns.RowIn(Math.Max(rowA, rowB), rows));
            }

            return spans;
        }

        // The trace's line at the fractional point `at`, between the points either side - null outside the trace.
        private static double? CodeAt(DeepTrace trace, double at)
        {
            if (double.IsNaN(at) || at < 0 || at > trace.Count - 1)
            {
                return null;
            }

            long i = Math.Min((long)Math.Floor(at), trace.Count - 2);
            if (i < 0)
            {
                return trace.Codes[0];
            }

            double before = trace.Codes[i];
            return before + (at - i) * (trace.Codes[i + 1] - before);
        }

        private static short RowIn(double row, int rows) => (short)Math.Clamp((int)Math.Floor(row), 0, Math.Max(0, rows - 1));
    }
}
