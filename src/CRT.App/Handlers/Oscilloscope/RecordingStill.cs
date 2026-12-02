using System;
using Avalonia;
using Handlers.Geometry;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE PICTURE OF A RECORDING (owner decision, 2026-12-01: no picture is stored for a deep capture - "this should be
    // calculated from the data"): the oscilloscope's screen as it was captured - its time and volts per division, its offset and
    // trigger - and the one trace it was captured by, none laid over it (owner decision, 2026-12-02). Drawn into plain pixels,
    // with no control and on any thread: a thumbnail, the picture beside a new capture, the picture in the component info
    // window.
    // ###########################################################################################
    public static class RecordingStill
    {
        private const double HeightOfWidth = 0.6;

        // As wide as asked, within what a picture is drawn at.
        public static PixelSize SizeFor(int width)
        {
            int held = Math.Clamp(width, 32, 2400);
            return new PixelSize(held, Math.Max(20, (int)Math.Round(held * HeightOfWidth)));
        }

        // ###########################################################################################
        // The picture, row after row of size.Width pixels - each an int, blue, green, red and alpha from its lowest byte, all of
        // them opaque.
        // ###########################################################################################
        public static int[] Draw(DeepTrace trace, PixelSize size)
        {
            ArgumentNullException.ThrowIfNull(trace);

            var pixels = new int[size.Width * size.Height];
            Array.Fill(pixels, unchecked((int)ScopeScreenColors.Background));

            // Room for the 0 V marker on the left, the trigger's level on the right and its moment on top - as the live screen's,
            // smaller on a small picture.
            double unit = size.Width / 900.0;
            int across = Math.Max(1, trace.ScreenDivisions);
            Rect grid = VirtualScopeGeometry.GridIn(
                new Rect(0, 0, size.Width, size.Height).Deflate(new Thickness(30 * unit, 22 * unit, 22 * unit, 10 * unit)), across);
            int left = (int)Math.Round(grid.Left);
            int top = (int)Math.Round(grid.Top);
            int columns = (int)Math.Round(grid.Width);
            int rows = (int)Math.Round(grid.Height);

            if (columns < 2 || rows < 2)
            {
                return pixels;
            }

            var canvas = new Canvas(pixels, size.Width, size.Height);
            canvas.Grid(left, top, columns, rows, across);

            ReplayView view = ReplayView.Of(trace);
            WaveformPreamble preamble = trace.Preamble;
            double offset = view.OffsetFor(trace.Channel);
            var screen = new Rect(0, 0, columns, rows);
            double RowOfVolts(double volts) => VirtualScopeGeometry.YOf(volts, offset, view.VoltsPerDivision, screen);
            double RowOfCode(double code) => RowOfVolts((code - preamble.YOrigin - preamble.YReference) * preamble.YIncrement);

            double secondsPerColumn = view.SecondsPerDivision * across / columns;
            double leftSeconds = view.TimeOffset - view.SecondsPerDivision * across / 2;
            canvas.Trace(
                DeepTraceColumns.Of(trace, leftSeconds, secondsPerColumn, columns, rows, RowOfCode),
                left,
                top,
                rows,
                Math.Max(1, (int)Math.Round(1.6 * unit)));

            int marker = Math.Max(2, (int)Math.Round(8 * unit));
            canvas.Arrow(left - 1, top + (int)Math.Round(RowOfVolts(0)), marker, ScopeScreenColors.Channel1, pointsRight: true);

            if (view.TriggerLevel is double level)
            {
                canvas.Arrow(left + columns + 1, top + (int)Math.Round(RowOfVolts(level)), marker, ScopeScreenColors.Trigger, pointsRight: false);
            }

            double triggerColumn = VirtualScopeGeometry.XOf(0, view.TimeOffset, view.SecondsPerDivision, screen, across);
            if (triggerColumn >= 0 && triggerColumn <= columns)
            {
                canvas.ArrowDown(left + (int)Math.Round(triggerColumn), top - 1, marker);
            }

            return pixels;
        }

        // The pixels with what is drawn on them, each held inside.
        private sealed class Canvas(int[] pixels, int width, int height)
        {
            public void Grid(int left, int top, int columns, int rows, int across)
            {
                for (int i = 0; i <= across; i++)
                {
                    this.Vertical(left + (int)Math.Round(i * (double)columns / across), top, rows, i == 0 || i == across ? ScopeScreenColors.Axis : ScopeScreenColors.Grid);
                }

                for (int j = 0; j <= VirtualScopeGeometry.VerticalDivisions; j++)
                {
                    this.Horizontal(
                        left,
                        top + (int)Math.Round(j * (double)rows / VirtualScopeGeometry.VerticalDivisions),
                        columns,
                        j is 0 or VirtualScopeGeometry.VerticalDivisions ? ScopeScreenColors.Axis : ScopeScreenColors.Grid);
                }

                this.Vertical(left + columns / 2, top, rows, ScopeScreenColors.Axis);
                this.Horizontal(left, top + rows / 2, columns, ScopeScreenColors.Axis);
            }

            // The trace over what is there, `thick` pixels of it.
            public void Trace(ColumnSpan[] spans, int left, int top, int rows, int thick)
            {
                for (int column = 0; column < spans.Length; column++)
                {
                    if (spans[column].IsNone)
                    {
                        continue;
                    }

                    int from = spans[column].Top;
                    int to = Math.Min(spans[column].Bottom + thick - 1, rows - 1);

                    for (int wide = 0; wide < thick && column + wide < spans.Length; wide++)
                    {
                        this.Vertical(left + column + wide, top + from, to - from + 1, ScopeScreenColors.Channel1);
                    }
                }
            }

            // A triangle pointing at (x, y) from its side.
            public void Arrow(int x, int y, int length, uint color, bool pointsRight)
            {
                for (int step = 0; step < length; step++)
                {
                    int half = step * 2 / 3;
                    this.Vertical(pointsRight ? x - step : x + step, y - half, (2 * half) + 1, color);
                }
            }

            // A triangle pointing down at (x, y) from above.
            public void ArrowDown(int x, int y, int length)
            {
                for (int step = 0; step < length; step++)
                {
                    int half = step * 2 / 3;
                    this.Horizontal(x - half, y - step, (2 * half) + 1, ScopeScreenColors.Trigger);
                }
            }

            private void Vertical(int x, int y, int length, uint color)
            {
                for (int i = 0; i < length; i++)
                {
                    this.Set(x, y + i, color);
                }
            }

            private void Horizontal(int x, int y, int length, uint color)
            {
                for (int i = 0; i < length; i++)
                {
                    this.Set(x + i, y, color);
                }
            }

            private void Set(int x, int y, uint color)
            {
                if (x >= 0 && y >= 0 && x < width && y < height)
                {
                    pixels[(y * width) + x] = unchecked((int)color);
                }
            }
        }
    }
}
