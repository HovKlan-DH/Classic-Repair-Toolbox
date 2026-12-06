using System;
using System.Collections.Generic;
using Avalonia;
using Handlers.DataHandling;
using Handlers.Oscilloscope;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // WHERE A POINT OF A TRACE STANDS ON CRT'S OSCILLOSCOPE SCREEN (VirtualScopeView, 2026-11-30): as on the oscilloscope,
    // the middle of the grid is the time offset across and the channel's 0 V less its offset down - so a trace stands on
    // the same divisions there as on the oscilloscope's own screen. The grid is as many divisions across as
    // the oscilloscope's screen points span (a Rigol's 1400 points 14, a Keysight's 10) and 8 high unless its model says otherwise
    // ("Y-axis divisions"; owner question, 2026-12-03: "does a scope always have 8 in the height"), each division square - or
    // somewhat wider than high on a wide, low screen.
    // ###########################################################################################
    public static class VirtualScopeGeometry
    {
        public const int VerticalDivisions = 8;

        // ###########################################################################################
        // How many divisions the screen's points span across, 10 when that cannot be told.
        // ###########################################################################################
        public static int HorizontalDivisions(int points, double secondsPerPoint, double secondsPerDivision)
        {
            if (points <= 0 || secondsPerPoint <= 0 || secondsPerDivision <= 0)
            {
                return 10;
            }

            return Math.Clamp((int)Math.Round(points * secondsPerPoint / secondsPerDivision), 1, 50);
        }

        // A division is never higher than it is wide, and at most so many times as wide as high.
        private const double WidestDivision = 1.35;

        // ###########################################################################################
        // The largest grid that fits the room, in its middle: of square divisions, or wider ones where the room is.
        // ###########################################################################################
        public static Rect GridIn(Rect room, int horizontalDivisions, int down = VerticalDivisions)
        {
            if (room.Width <= 0 || room.Height <= 0 || horizontalDivisions <= 0 || down <= 0)
            {
                return new Rect(room.Center, new Size(0, 0));
            }

            double high = Math.Min(room.Width / horizontalDivisions, room.Height / down);
            double wide = Math.Min(room.Width / horizontalDivisions, high * WidestDivision);
            var size = new Size(wide * horizontalDivisions, high * down);
            return new Rect(room.Center.X - size.Width / 2, room.Center.Y - size.Height / 2, size.Width, size.Height);
        }

        // ###########################################################################################
        // THE GRID'S LINES (owner request, 2026-12-04: "Can we try and have the grid as darker solid lines instead of the lighter dots?" - a dot
        // every fifth of a division, the look "Bench", until then): one between every two divisions, down and across, a pixel wide in a
        // discreet color (ScopeScreenColors.Grid) - none on the frame, which is an axis. Where they stand across, and where down.
        // ###########################################################################################
        public static (double[] Across, double[] Down) GridLines(Rect grid, int across, int down)
        {
            if (across <= 0 || down <= 0 || grid.Width <= 0 || grid.Height <= 0)
            {
                return ([], []);
            }

            var xs = new double[across - 1];
            var ys = new double[down - 1];

            for (int i = 1; i < across; i++)
            {
                xs[i - 1] = grid.Left + i * grid.Width / across;
            }

            for (int j = 1; j < down; j++)
            {
                ys[j - 1] = grid.Top + j * grid.Height / down;
            }

            return (xs, ys);
        }

        public static double XOf(double seconds, double timeOffset, double secondsPerDivision, Rect grid, int horizontalDivisions) =>
            grid.Center.X + (seconds - timeOffset) / secondsPerDivision * (grid.Width / horizontalDivisions);

        // ###########################################################################################
        // Where the data of the line at the pointer stands: right of the line at the grid's top, left of it where there is no room.
        // ###########################################################################################
        public static Point LabelBeside(double x, Size label, Rect grid)
        {
            const double FromLine = 8;
            const double FromTop = 6;
            double left = x + FromLine + label.Width <= grid.Right ? x + FromLine : x - FromLine - label.Width;

            return new Point(Math.Max(grid.Left, left), grid.Top + FromTop);
        }

        // The volts at a height of the screen - YOf the other way.
        public static double VoltsAt(double y, double channelOffset, double voltsPerDivision, Rect grid, int down = VerticalDivisions) =>
            (grid.Center.Y - y) / (grid.Height / down) * voltsPerDivision - channelOffset;

        // The middle of the screen's pixel at `at` - a line of one pixel drawn there is no wider, at any scaling.
        public static double OnPixel(double at, double scaling) => (Math.Floor(at * scaling) + 0.5) / scaling;

        // How large a screen's markings are - its values, markers and lines - by how wide it is: as they are up to 850, larger on a larger
        // one, to half as large again.
        public static double MarkingsUnit(double width) => Math.Clamp(width / 850, 1, 1.5);

        // Where the trigger level's marker is taken hold of, its level at `y`: right of the grid, with the level said beside it.
        public static Rect LevelMarker(double y, Rect grid, double unit = 1) => new(grid.Right, y - 11 * unit, 50 * unit, 22 * unit);

        // Anywhere along its line across the grid.
        public static Rect LevelLine(double y, Rect grid) => new(grid.Left, y - 6, grid.Width, 12);

        // ###########################################################################################
        // The marker of the trigger's moment over the grid, the trigger at `x`: a triangle pointing down at it - or, the trigger off the
        // screen, one at the edge it is past pointing out to it (owner request, 2026-12-04: zoomed where the pointer is, "it is okay to move
        // the horizontal trigger outside of view"). `unit` times as large.
        // ###########################################################################################
        public static Point[] TriggerMoment(double x, Rect grid, double unit = 1)
        {
            double y = grid.Top - 8 * unit;

            return x < grid.Left ? [new Point(grid.Left, y), new Point(grid.Left + 11 * unit, y - 6 * unit), new Point(grid.Left + 11 * unit, y + 6 * unit)]
                : x > grid.Right ? [new Point(grid.Right, y), new Point(grid.Right - 11 * unit, y - 6 * unit), new Point(grid.Right - 11 * unit, y + 6 * unit)]
                : [new Point(x - 7 * unit, grid.Top - 13 * unit), new Point(x + 7 * unit, grid.Top - 13 * unit), new Point(x, grid.Top - 3)];
        }

        // ###########################################################################################
        // Which way it triggers, drawn as an oscilloscope does, in a box 14 wide and 10 high at `corner`, `unit` times as large: rising,
        // falling - up and down again for either - or the pulse triggered on, up or down. Nothing for another kind of trigger.
        // ###########################################################################################
        public static Point[] TriggerSlope(string slope, Point corner, double unit = 1, PulseTrigger? pulse = null)
        {
            Point P(double x, double y) => new(corner.X + x * unit, corner.Y + y * unit);

            if (pulse is not null)
            {
                return pulse.High
                    ? [P(0, 10), P(4, 10), P(4, 0), P(10, 0), P(10, 10), P(14, 10)]
                    : [P(0, 0), P(4, 0), P(4, 10), P(10, 10), P(10, 0), P(14, 0)];
            }

            return TriggerEdges.Of(slope) switch
            {
                TriggerEdges.Rising => [P(0, 10), P(7, 10), P(7, 0), P(14, 0)],
                TriggerEdges.Falling => [P(0, 0), P(7, 0), P(7, 10), P(14, 10)],
                TriggerEdges.Either => [P(0, 10), P(4, 10), P(4, 0), P(10, 0), P(10, 10), P(14, 10)],
                _ => [],
            };
        }

        // Where the 0 V marker is taken hold of, its 0 V at `y`: left of the grid, where it is drawn.
        public static Rect ZeroMarker(double y, Rect grid, double unit = 1) => new(grid.Left - 28 * unit, y - 11 * unit, 28 * unit, 22 * unit);

        public static double YOf(double volts, double channelOffset, double voltsPerDivision, Rect grid, int down = VerticalDivisions) =>
            grid.Center.Y - (volts + channelOffset) / voltsPerDivision * (grid.Height / down);
    }
}
