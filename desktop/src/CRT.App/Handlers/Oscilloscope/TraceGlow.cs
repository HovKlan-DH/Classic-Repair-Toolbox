using System;
using System.Collections.Generic;
using Avalonia;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE SOFT HALO OF A TRACE (the trace "Glow", owner's pick 2026-12-03: "an even line with a soft halo") on the screen (VirtualScopeView) and
    // on a picture of a recording (RecordingStill): the rows the trace takes, blurred, and how much of its color each pixel gets, row after
    // row. Softer the further from the line, and at most Most where it runs up and down so densely that its halos lie over each other.
    //
    // THE SCREEN'S IS WORKED OUT ON A COARSER GRID AND DRAWN LARGER - it is soft anyway, and drawn 25 times a second: as wide, faint lines
    // under the trace it took four times as long as the trace itself (measured the same day). One of these keeps what it works in from one
    // frame to the next, and belongs to one screen.
    // ###########################################################################################
    public sealed class TraceGlow
    {
        // Right beside a line that runs level, and where many lie over each other.
        private const double AtLine = 0.22;
        private const double Most = 0.4;

        // How far it spreads on a graph this wide, as a blur's deviation.
        public const double GraphWidth = 900;
        private const double Spread = 3.8;
        private const int Passes = 3;

        private float[] thisGlow = [];
        private float[] thisOther = [];
        private float[] thisSums = [];

        // ###########################################################################################
        // `spans` on a screen `rows` high, its line `thick` pixels; `size` is how large the graph is beside one GraphWidth pixels wide.
        // Held until the next is asked for.
        // ###########################################################################################
        public ReadOnlySpan<float> Of(ColumnSpan[] spans, int rows, int thick, double size)
        {
            ArgumentNullException.ThrowIfNull(spans);
            int columns = spans.Length;

            if (columns == 0 || rows <= 0)
            {
                return [];
            }

            int count = columns * rows;

            if (this.thisGlow.Length < count)
            {
                this.thisGlow = new float[count];
                this.thisOther = new float[count];
            }

            if (this.thisSums.Length < columns)
            {
                this.thisSums = new float[columns];
            }

            Span<float> glow = this.thisGlow.AsSpan(0, count);
            glow.Clear();

            for (int column = 0; column < columns; column++)
            {
                if (!spans[column].IsNone)
                {
                    for (int row = spans[column].Top; row <= Math.Min(spans[column].Bottom + thick - 1, rows - 1); row++)
                    {
                        glow[(row * columns) + column] = 1;
                    }
                }
            }

            double deviation = Math.Clamp(Spread * size, 1.2, 9);
            int radius = Math.Max(1, (int)Math.Round(deviation));
            Span<float> other = this.thisOther.AsSpan(0, count);

            for (int pass = 0; pass < Passes; pass++)
            {
                TraceGlow.Across(glow, other, columns, rows, radius);
                TraceGlow.Down(other, glow, this.thisSums.AsSpan(0, columns), columns, rows, radius);
            }

            // What a level line of this thickness is blurred to at its middle is AtLine.
            float scale = (float)(AtLine * deviation * Math.Sqrt(2 * Math.PI) / Math.Max(1, thick) / Most);

            for (int i = 0; i < glow.Length; i++)
            {
                glow[i] = glow[i] < 1e-4f ? 0 : (float)Most * (1 - MathF.Exp(-glow[i] * scale));
            }

            return glow;
        }

        // ###########################################################################################
        // The rows a line takes in each column of a screen `columns` wide and `rows` high, its points in the screen's own measure. A point of
        // no number breaks the line.
        // ###########################################################################################
        public static ColumnSpan[] SpansOf(IReadOnlyList<Point> line, int columns, int rows)
        {
            ArgumentNullException.ThrowIfNull(line);

            var spans = new ColumnSpan[Math.Max(0, columns)];
            Array.Fill(spans, ColumnSpan.None);

            for (int i = 1; i < line.Count && rows > 0; i++)
            {
                (Point from, Point to) = line[i - 1].X <= line[i].X ? (line[i - 1], line[i]) : (line[i], line[i - 1]);

                if (double.IsNaN(from.X + from.Y + to.X + to.Y))
                {
                    continue;
                }

                for (int column = Math.Max(0, (int)Math.Floor(from.X)); column <= Math.Min(columns - 1, (int)Math.Floor(to.X)); column++)
                {
                    double first = TraceGlow.At(from, to, Math.Max(from.X, column));
                    double last = TraceGlow.At(from, to, Math.Min(to.X, column + 1));

                    // Straight up or down, all of it is in the one column.
                    (first, last) = to.X - from.X < 1e-9 ? (from.Y, to.Y) : (first, last);
                    short top = TraceGlow.RowIn(Math.Min(first, last), rows);
                    short bottom = TraceGlow.RowIn(Math.Max(first, last), rows);
                    spans[column] = spans[column].IsNone
                        ? new ColumnSpan(top, bottom)
                        : new ColumnSpan(Math.Min(spans[column].Top, top), Math.Max(spans[column].Bottom, bottom));
                }
            }

            return spans;
        }

        private static double At(Point from, Point to, double x) =>
            to.X - from.X < 1e-9 ? from.Y : from.Y + (x - from.X) / (to.X - from.X) * (to.Y - from.Y);

        private static short RowIn(double row, int rows) => (short)Math.Clamp((int)Math.Floor(row), 0, rows - 1);

        // Each pixel the average of those within `radius` of it along its row; outside the screen there is nothing.
        private static void Across(ReadOnlySpan<float> from, Span<float> to, int columns, int rows, int radius)
        {
            float share = 1f / ((2 * radius) + 1);

            for (int row = 0; row < rows; row++)
            {
                ReadOnlySpan<float> source = from.Slice(row * columns, columns);
                Span<float> target = to.Slice(row * columns, columns);
                float sum = 0;

                for (int column = -radius; column < columns; column++)
                {
                    int entering = column + radius;
                    int leaving = column - radius - 1;
                    sum += entering < columns ? source[entering] : 0;
                    sum -= leaving >= 0 ? source[leaving] : 0;

                    if (column >= 0)
                    {
                        target[column] = sum * share;
                    }
                }
            }
        }

        private static void Down(ReadOnlySpan<float> from, Span<float> to, Span<float> sums, int columns, int rows, int radius)
        {
            float share = 1f / ((2 * radius) + 1);
            sums.Clear();

            for (int row = -radius; row < rows; row++)
            {
                if (row + radius < rows)
                {
                    ReadOnlySpan<float> entering = from.Slice((row + radius) * columns, columns);

                    for (int column = 0; column < sums.Length; column++)
                    {
                        sums[column] += entering[column];
                    }
                }

                if (row - radius - 1 >= 0)
                {
                    ReadOnlySpan<float> leaving = from.Slice((row - radius - 1) * columns, columns);

                    for (int column = 0; column < sums.Length; column++)
                    {
                        sums[column] -= leaving[column];
                    }
                }

                if (row >= 0)
                {
                    Span<float> target = to.Slice(row * columns, columns);

                    for (int column = 0; column < sums.Length; column++)
                    {
                        target[column] = sums[column] * share;
                    }
                }
            }
        }
    }
}
