using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Handlers.DataHandling;

namespace Handlers.Oscilloscope
{
    // The value of a line of the grid, and where it is: 0 the screen's left or top edge, 1 its right or bottom one.
    public readonly record struct ScopeAxisLabel(double At, string Text);

    // ###########################################################################################
    // THE VALUES ALONG THE AXES OF CRT'S OSCILLOSCOPE SCREEN AND ITS PICTURES (owner request, 2026-12-02: "show the value per vertical and
    // horizontal division in its axisis"): under each vertical line its time from the MIDDLE of the screen, whatever is shown there (owner
    // request, the same day: "have the middle position as 0 and then each side a + or - representation of the T/DIV") - from the TRIGGER where
    // a replay is zoomed off it (timeOffset, the middle's time from the trigger; owner request, 2026-12-04) - left of each
    // horizontal line its volts - one unit along an axis, to a tenth of a division, with no more digits than that. Where there is no room for every one, every
    // second, third, ... counted from the middle line (Shown).
    // ###########################################################################################
    public static class ScopeAxes
    {
        // What is so little under a unit is that unit.
        private const double AHair = 1 - 1e-9;

        // The times of the vertical lines, from the trigger, the middle of the screen `timeOffset` seconds from it.
        public static IReadOnlyList<ScopeAxisLabel> Times(double secondsPerDivision, int across, double timeOffset = 0)
        {
            if (across <= 0 || !(secondsPerDivision > 0) || !double.IsFinite(secondsPerDivision) || !double.IsFinite(timeOffset))
            {
                return [];
            }

            double half = across / 2.0;
            double most = Math.Abs(timeOffset) + Math.Max(1, half) * secondsPerDivision;
            (double scale, string unit) = most >= AHair ? (1, "s") : most >= 1e-3 * AHair ? (1e-3, "ms") : most >= 1e-6 * AHair ? (1e-6, MicroSign.Sign + "s") : (1e-9, "ns");

            return Enumerable.Range(0, across + 1)
                .Select(line => new ScopeAxisLabel(
                    line / (double)across, ScopeAxes.Text(timeOffset + (line - half) * secondsPerDivision, secondsPerDivision, scale, unit)))
                .ToList();
        }

        // The volts of the horizontal lines, the uppermost first, 0 V standing `offset` volts over the middle.
        public static IReadOnlyList<ScopeAxisLabel> Volts(double offset, double voltsPerDivision, int lines = Geometry.VirtualScopeGeometry.VerticalDivisions)
        {
            if (!(voltsPerDivision > 0) || !double.IsFinite(offset) || !double.IsFinite(voltsPerDivision) || lines <= 0)
            {
                return [];
            }

            (double scale, string unit) = voltsPerDivision >= 0.1 * AHair ? (1, "V") : voltsPerDivision >= 1e-4 * AHair ? (1e-3, "mV") : (1e-6, MicroSign.Sign + "V");

            return Enumerable.Range(0, lines + 1)
                .Select(line => new ScopeAxisLabel(
                    line / (double)lines, ScopeAxes.Text((lines / 2.0 - line) * voltsPerDivision - offset, voltsPerDivision, scale, unit)))
                .ToList();
        }

        // ###########################################################################################
        // The labels there is room for, `size` the room the largest takes and `division` that between two lines: each, or every second,
        // third, ..., the middle line's always among them.
        // ###########################################################################################
        public static IEnumerable<ScopeAxisLabel> Shown(IReadOnlyList<ScopeAxisLabel> labels, double size, double division)
        {
            if (!(division > 0) || !(size > 0))
            {
                return [];
            }

            int every = Math.Max(1, (int)Math.Ceiling(size / division));
            int middle = labels.Count / 2;

            return labels.Where((_, line) => (line - middle) % every == 0);
        }

        private static string Text(double value, double perDivision, double scale, string unit)
        {
            int decimals = Math.Clamp((int)Math.Ceiling(-Math.Log10(perDivision / scale / 10) - 1e-9), 0, 9);
            double rounded = Math.Round(value / scale, decimals, MidpointRounding.AwayFromZero);

            return (rounded == 0 ? 0 : rounded).ToString(decimals == 0 ? "0" : "0." + new string('#', decimals), CultureInfo.InvariantCulture) + unit;
        }
    }
}
