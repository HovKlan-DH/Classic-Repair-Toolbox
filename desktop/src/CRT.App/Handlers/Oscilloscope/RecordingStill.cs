using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Avalonia;
using Handlers.Geometry;
using SkiaSharp;

namespace Handlers.Oscilloscope
{
    // ###########################################################################################
    // THE PICTURE OF A RECORDING (owner decision, 2026-12-01: no picture is stored for a deep capture - "this should be
    // calculated from the data"): the oscilloscope's screen as it was captured - its time and volts per division, its offset and
    // trigger - and the one trace it was captured by, none laid over it (owner decision, 2026-12-02) - or the view chosen for it
    // ("Set view as thumbnail", owner request the same day; RecordingView). With the values along its axes (ScopeAxes) where it is drawn
    // large - on a thumbnail nobody could read them - and looking as the screen itself does: its dots, its trace's halo. Drawn into plain pixels,
    // with no control and on any thread: a thumbnail, the picture beside a new capture, the picture in the component info
    // window.
    // ###########################################################################################
    public static class RecordingStill
    {
        // A recording's picture is this high for its width - and so is a replay laid over it (RecordingHoverReplay).
        public const double HeightOfWidth = 0.6;

        // A picture this wide has the values along its axes, their letters so many of its 900ths high.
        private const int LeastWidthWithAxes = 500;
        private const double AxisTextSize = 15;

        // The 0 V flag's words, bold - one for every picture, on any thread (a typeface is read only), never let go of.
        private static readonly SKTypeface Bold = SKTypeface.FromFamilyName(null, SKFontStyle.Bold) ?? SKTypeface.Default;

        // As wide as asked, within what a picture is drawn at.
        public static PixelSize SizeFor(int width)
        {
            int held = Math.Clamp(width, 32, 2400);
            return new PixelSize(held, Math.Max(20, (int)Math.Round(held * HeightOfWidth)));
        }

        // ###########################################################################################
        // The picture, row after row of size.Width pixels - each an int, blue, green, red and alpha from its lowest byte, all of
        // them opaque. `thumbnailView` is the view its baseline's row says - "" as captured.
        // ###########################################################################################
        public static int[] Draw(DeepTrace trace, PixelSize size, string? thumbnailView = null)
        {
            ArgumentNullException.ThrowIfNull(trace);

            var pixels = new int[size.Width * size.Height];
            Array.Fill(pixels, unchecked((int)ScopeScreenColors.Background));

            // Room for the 0 V marker on the left, the trigger's level on the right and its moment on top - as the live screen's,
            // smaller on a small picture.
            double unit = size.Width / 900.0;
            int across = Math.Max(1, trace.ScreenDivisions);
            int down = Math.Max(1, trace.DivisionsDown);
            bool hasAxes = size.Width >= LeastWidthWithAxes;
            Thickness round = hasAxes ? new Thickness(62 * unit, 22 * unit, 62 * unit, 28 * unit) : new Thickness(30 * unit, 22 * unit, 22 * unit, 10 * unit);
            Rect grid = VirtualScopeGeometry.GridIn(new Rect(0, 0, size.Width, size.Height).Deflate(round), across, down);
            int left = (int)Math.Round(grid.Left);
            int top = (int)Math.Round(grid.Top);
            int columns = (int)Math.Round(grid.Width);
            int rows = (int)Math.Round(grid.Height);

            if (columns < 2 || rows < 2)
            {
                return pixels;
            }

            var canvas = new Canvas(pixels, size.Width, size.Height);
            (ReplayView view, double moment) = ReplayView.OfPicture(trace, thumbnailView);
            WaveformPreamble preamble = trace.Preamble;
            double offset = view.OffsetFor(trace.Channel);
            var screen = new Rect(0, 0, columns, rows);
            double RowOfVolts(double volts) => VirtualScopeGeometry.YOf(volts, offset, view.VoltsPerDivision, screen, down);
            double RowOfCode(double code) => RowOfVolts((code - preamble.YOrigin - preamble.YReference) * preamble.YIncrement);

            canvas.Grid(left, top, columns, rows, across, down, RowOfVolts(0));

            double secondsPerColumn = view.SecondsPerDivision * across / columns;
            double leftSeconds = moment + view.TimeOffset - view.SecondsPerDivision * across / 2;

            // Where its trigger stands - off the middle where it was zoomed where the pointer was, and maybe off the picture.
            double triggerX = grid.Left + (0.5 - view.TimeOffset / (view.SecondsPerDivision * across)) * grid.Width;
            ColumnSpan[] spans = DeepTraceColumns.Of(trace, leftSeconds, secondsPerColumn, columns, rows, RowOfCode);
            int thick = Math.Max(1, (int)Math.Round(ScopeScreenColors.TraceWidth * unit));
            int dash = Math.Max(2, (int)Math.Round(ScopeScreenColors.LevelLineDash * unit));
            if (view.TriggerLevel is double dashed && RowOfVolts(dashed) is var levelRow && levelRow >= 0 && levelRow <= rows)
            {
                canvas.Dashed(left, top + (int)Math.Round(levelRow), columns, dash);
            }

            if (triggerX >= grid.Left && triggerX <= grid.Right)
            {
                canvas.DashedDown((int)Math.Round(triggerX), top, rows, dash);
            }

            canvas.Glow(new TraceGlow().Of(spans, rows, thick, columns / TraceGlow.GraphWidth), left, top, columns);
            canvas.Trace(spans, left, top, rows, thick);

            // 0 V: on a picture with its values written, the live screen's flag saying "0V" (DrawAxes); on a smaller one, which writes no
            // value, a small arrow.
            int marker = Math.Max(2, (int)Math.Round(8 * unit));
            if (!hasAxes)
            {
                canvas.Arrow(left - 1, top + (int)Math.Round(RowOfVolts(0)), marker, ScopeScreenColors.Channel1, pointsRight: true);
            }

            if (view.TriggerLevel is double level)
            {
                canvas.Arrow(left + columns + 1, top + (int)Math.Round(RowOfVolts(level)), marker, ScopeScreenColors.Trigger, pointsRight: false);
            }

            // Off the picture, a marker at the edge it is past points to it.
            int sideways = top - 2 - (marker * 2 / 3);
            if (triggerX < grid.Left)
            {
                canvas.Arrow(left, sideways, marker, ScopeScreenColors.Trigger, pointsRight: false);
            }
            else if (triggerX > grid.Right)
            {
                canvas.Arrow(left + columns, sideways, marker, ScopeScreenColors.Trigger, pointsRight: true);
            }
            else
            {
                canvas.ArrowDown((int)Math.Round(triggerX), top - 1, marker);
            }

            if (hasAxes)
            {
                RecordingStill.DrawAxes(pixels, size, grid, ScopeAxes.Times(view.SecondsPerDivision, across, view.TimeOffset), ScopeAxes.Volts(offset, view.VoltsPerDivision, down),
                    BaselineSettingWords.TriggerLevel(view.TriggerLevel), RowOfVolts(view.TriggerLevel ?? 0), RowOfVolts(0), view, triggerX, unit);
            }

            return pixels;
        }

        // ###########################################################################################
        // The values along the axes, written by Skia - Avalonia's own drawing is the UI thread's - the volts left of the grid, the 0 V flag
        // among them as the live screen's (VirtualScopeGeometry.ZeroFlag), the trigger's level right of its own marker, and which way it
        // triggers beside its moment.
        // ###########################################################################################
        private static void DrawAxes(
            int[] pixels, PixelSize size, Rect grid, IReadOnlyList<ScopeAxisLabel> times, IReadOnlyList<ScopeAxisLabel> volts, string? level, double levelRow,
            double zeroRow, ReplayView view, double triggerX, double unit)
        {
            GCHandle pinned = GCHandle.Alloc(pixels, GCHandleType.Pinned);

            try
            {
                using SKSurface? surface = SKSurface.Create(
                    new SKImageInfo(size.Width, size.Height, SKColorType.Bgra8888, SKAlphaType.Opaque), pinned.AddrOfPinnedObject(), size.Width * sizeof(int));

                if (surface is null)
                {
                    return;
                }

                using var font = new SKFont(SKTypeface.Default, (float)(AxisTextSize * unit)) { Edging = SKFontEdging.Antialias };
                using var paint = new SKPaint { Color = new SKColor(ScopeScreenColors.AxisText), IsAntialias = true };
                float height = (float)(AxisTextSize * unit);

                foreach (ScopeAxisLabel label in ScopeAxes.Shown(times, WidestOf(times, font) + 8 * unit, grid.Width / Math.Max(1, times.Count - 1)))
                {
                    surface.Canvas.DrawText(
                        label.Text, (float)(grid.Left + label.At * grid.Width), (float)(grid.Bottom + 8 * unit) + height * 0.8f, SKTextAlign.Center, font, paint);
                }

                double zeroY = grid.Top + zeroRow;
                double flagY = Math.Clamp(zeroY, grid.Top, grid.Bottom);

                foreach (ScopeAxisLabel label in ScopeAxes.Shown(volts, height * 1.2, grid.Height / Math.Max(1, volts.Count - 1)))
                {
                    double y = grid.Top + label.At * grid.Height;

                    if (!(Math.Abs(y - flagY) < VirtualScopeGeometry.ZeroFlagClear * height))
                    {
                        surface.Canvas.DrawText(label.Text, (float)(grid.Left - 13 * unit), (float)y + height * 0.35f, SKTextAlign.Right, font, paint);
                    }
                }

                RecordingStill.DrawZeroFlag(surface.Canvas, flagY, VirtualScopeGeometry.OffScreen(zeroY, grid), grid, height);

                using var orange = new SKPaint { Color = new SKColor(ScopeScreenColors.Trigger), IsAntialias = true, StrokeWidth = (float)(1.8 * unit) };

                if (level is not null && levelRow >= 0 && levelRow <= grid.Height)
                {
                    surface.Canvas.DrawText(
                        level, (float)(grid.Right + 13 * unit), (float)(grid.Top + levelRow) + height * 0.35f, SKTextAlign.Left, font, orange);
                }

                Point[] edge = triggerX >= grid.Left && triggerX <= grid.Right
                    ? VirtualScopeGeometry.TriggerSlope(view.TriggerSlope, new Point(triggerX + 12 * unit, grid.Top - 14 * unit), unit, view.Pulse)
                    : [];

                for (int i = 1; i < edge.Length; i++)
                {
                    surface.Canvas.DrawLine((float)edge[i - 1].X, (float)edge[i - 1].Y, (float)edge[i].X, (float)edge[i].Y, orange);
                }

                surface.Canvas.Flush();
            }
            finally
            {
                pinned.Free();
            }

            static double WidestOf(IReadOnlyList<ScopeAxisLabel> labels, SKFont font) => labels.Count == 0 ? 0 : labels.Max(label => font.MeasureText(label.Text));
        }

        // The 0 V flag at `y`, its "0V" `textSize` - the volt labels' - as the live screen draws it.
        private static void DrawZeroFlag(SKCanvas canvas, double y, int offScreen, Rect grid, double textSize)
        {
            using var fill = new SKPaint { Color = new SKColor(ScopeScreenColors.Channel1), IsAntialias = true, Style = SKPaintStyle.Fill };

            foreach (Point[] shape in VirtualScopeGeometry.ZeroFlag(y, grid.Left, textSize, offScreen))
            {
                using var path = new SKPath();
                path.MoveTo((float)shape[0].X, (float)shape[0].Y);

                foreach (Point corner in shape.Skip(1))
                {
                    path.LineTo((float)corner.X, (float)corner.Y);
                }

                path.Close();
                canvas.DrawPath(path, fill);
            }

            using var font = new SKFont(RecordingStill.Bold, (float)textSize) { Edging = SKFontEdging.Antialias };
            using var ink = new SKPaint { Color = new SKColor(ScopeScreenColors.Background), IsAntialias = true };
            Rect place = VirtualScopeGeometry.ZeroFlagLabel(y, grid.Left, textSize);
            canvas.DrawText(VirtualScopeWording.ZeroFlag, (float)place.Center.X, (float)(place.Center.Y + textSize * 0.35), SKTextAlign.Center, font, ink);
        }

        // The pixels with what is drawn on them, each held inside.
        private sealed class Canvas(int[] pixels, int width, int height)
        {
            // Its lines, a pixel each; its axes the middle across and - where it is on the screen - 0 V.
            public void Grid(int left, int top, int columns, int rows, int across, int down, double zeroRow)
            {
                (double[] xs, double[] ys) = VirtualScopeGeometry.GridLines(new Rect(left, top, columns, rows), across, down);

                foreach (double x in xs)
                {
                    this.Vertical((int)Math.Round(x), top, rows + 1, ScopeScreenColors.Grid);
                }

                foreach (double y in ys)
                {
                    this.Horizontal(left, (int)Math.Round(y), columns + 1, ScopeScreenColors.Grid);
                }

                foreach (int x in new[] { left, left + columns / 2, left + columns })
                {
                    this.Vertical(x, top, rows + 1, ScopeScreenColors.Axis);
                }

                foreach (int y in new[] { top, top + rows })
                {
                    this.Horizontal(left, y, columns + 1, ScopeScreenColors.Axis);
                }

                if (zeroRow >= 0 && zeroRow <= rows)
                {
                    this.Horizontal(left, top + (int)Math.Round(zeroRow), columns, ScopeScreenColors.Axis);
                }
            }

            // The trigger level's discreet dashed line, `dash` pixels on and off.
            public void Dashed(int left, int y, int columns, int dash)
            {
                for (int x = 0; x <= columns; x++)
                {
                    if (x / dash % 2 == 0)
                    {
                        this.Mix(left + x, y, ScopeScreenColors.Trigger, (float)ScopeScreenColors.LevelLineShare);
                    }
                }
            }

            // The trigger moment's discreet dashed line, down the grid at `x`.
            public void DashedDown(int x, int top, int rows, int dash)
            {
                for (int y = 0; y <= rows; y++)
                {
                    if (y / dash % 2 == 0)
                    {
                        this.Mix(x, top + y, ScopeScreenColors.Trigger, (float)ScopeScreenColors.LevelLineShare);
                    }
                }
            }

            // The trace's halo mixed into what is there.
            public void Glow(ReadOnlySpan<float> glow, int left, int top, int columns)
            {
                for (int i = 0; i < glow.Length; i++)
                {
                    if (glow[i] > 0.002f)
                    {
                        this.Mix(left + i % columns, top + i / columns, ScopeScreenColors.Channel1, glow[i]);
                    }
                }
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

            private void Mix(int x, int y, uint color, float share)
            {
                if (x < 0 || y < 0 || x >= width || y >= height)
                {
                    return;
                }

                uint under = unchecked((uint)pixels[(y * width) + x]);
                uint mixed = 0xFF000000;

                for (int shift = 0; shift <= 16; shift += 8)
                {
                    float from = (under >> shift) & 0xFF;
                    float to = (color >> shift) & 0xFF;
                    mixed |= (uint)(from + (to - from) * share + 0.5f) << shift;
                }

                pixels[(y * width) + x] = unchecked((int)mixed);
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
