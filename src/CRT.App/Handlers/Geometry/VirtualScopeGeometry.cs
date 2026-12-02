using System;
using Avalonia;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // WHERE A POINT OF A TRACE STANDS ON CRT'S OSCILLOSCOPE SCREEN (VirtualScopeView, 2026-11-30): as on the oscilloscope,
    // the middle of the grid is the time offset across and the channel's 0 V less its offset down - so a trace stands on
    // the same divisions there as on the oscilloscope's own screen. The grid is 8 divisions high and as many across as
    // the oscilloscope's screen points span (a Rigol's 1400 points 14, a Keysight's 10), each division square.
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

        // ###########################################################################################
        // The largest grid of square divisions that fits the room, in its middle.
        // ###########################################################################################
        public static Rect GridIn(Rect room, int horizontalDivisions)
        {
            if (room.Width <= 0 || room.Height <= 0 || horizontalDivisions <= 0)
            {
                return new Rect(room.Center, new Size(0, 0));
            }

            double division = Math.Min(room.Width / horizontalDivisions, room.Height / VerticalDivisions);
            var size = new Size(division * horizontalDivisions, division * VerticalDivisions);
            return new Rect(room.Center.X - size.Width / 2, room.Center.Y - size.Height / 2, size.Width, size.Height);
        }

        public static double XOf(double seconds, double timeOffset, double secondsPerDivision, Rect grid, int horizontalDivisions) =>
            grid.Center.X + (seconds - timeOffset) / secondsPerDivision * (grid.Width / horizontalDivisions);

        public static double YOf(double volts, double channelOffset, double voltsPerDivision, Rect grid) =>
            grid.Center.Y - (volts + channelOffset) / voltsPerDivision * (grid.Height / VerticalDivisions);
    }
}
