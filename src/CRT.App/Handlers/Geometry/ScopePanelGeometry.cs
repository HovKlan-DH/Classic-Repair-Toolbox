using System;
using System.Collections.Generic;
using System.Linq;
using Avalonia;

namespace Handlers.Geometry
{
    // Where a screen's controls and readings stand, the room they take of it, and whether each one's name stands over its value.
    public sealed record ScopePanelLayout(Thickness Room, IReadOnlyList<Rect> Controls, IReadOnlyList<Rect> Readings, bool IsTwoLines);

    // Where "Trigger type"'s name and the word for the kind picked are drawn, and how much smaller than their own sizes.
    public sealed record TriggerTypeTexts(Rect Name, Rect Word, double Scale);

    // ###########################################################################################
    // THE CONTROLS AND READINGS INSIDE THE SCOPE'S SCREEN (VirtualScopeView; owner request, 2026-12-03: "incorporate these controls into
    // the "scope image, above the status numbers"): the controls in a strip over the graph and the readings in one under it, so the graph has
    // all the width - the look "Bench", which the owner picked the same day. Each name beside its value, or over it where there is no room
    // for that. By the screen's size alone, so nothing in it moves as the trace is turned or zoomed.
    // ###########################################################################################
    public static class ScopePanelGeometry
    {
        private const double Edge = 10;
        private const double Gap = 8;

        // Between the values along the time axis and the readings.
        private const double UnderAxis = 5;

        private const double OneLine = 30;
        private const double TwoLines = 38;

        // The least room a name beside its value has: "Trigger level  -880mV" with its arrows, "Vavg  -1.234V", "Frequency  985.257 kHz".
        private const double ControlOnOneLine = 150;
        private const double ReadingOnOneLine = 108;
        private const double FrequencyOnOneLine = 152;

        // "985.257 kHz" is longer than "-880mV": the frequency - the LAST reading since 2026-12-04 (owner request: "move this as the last in the
        // row, after "Duty"") - is so much wider than the others where they are not all wide enough for it. 1.75, since the sixth reading,
        // "Duty" (owner request, 2026-12-04), left "1.28090 MHz" cut off at 1.5 in the capture window.
        private const double LastReadingWider = 1.75;

        // "Trigger type" holds its three kinds AND the word for the one picked (owner request, 2026-12-04: "how can we also show the text for
        // it, so it is clear?"): so much wider than the other controls - its name and word beside each other on its one line, the others'
        // names beside their values as long as they were before; on the line over its kinds, where every name stands over its value, more,
        // as each cell is narrow then.
        private const double WiderOnOneLine = 1.2;
        private const double WiderOnTwoLines = 1.5;

        // `unit` is how large the screen's markings are; the control at `widerControl` - "Trigger type" - wider than the others, none for -1.
        public static ScopePanelLayout Of(Size size, double unit, int controls, int readings, int widerControl = -1)
        {
            if ((controls == 0 && readings == 0) || size.Width <= 0 || size.Height <= 0)
            {
                return new ScopePanelLayout(default, [], [], true);
            }

            double room = size.Width - 2 * Edge * unit;
            double gap = Gap * unit;

            // `count` cells, one of them `wider` times as wide as the others: how wide the others are.
            double WidthOf(int count, double wider) => Math.Max(0, (room - (count - 1) * gap) / Math.Max(1, count - 1 + wider));

            // Rather all of them equally wide, where each has room for the longest.
            double last = WidthOf(readings, 1) >= FrequencyOnOneLine * unit ? 1 : LastReadingWider;
            bool hasWider = widerControl >= 0 && widerControl < controls;
            double wide = hasWider ? WiderOnOneLine : 1;
            double control = WidthOf(controls, wide);
            double reading = WidthOf(readings, last);

            bool isTwoLines =
                (controls > 0 && control < ControlOnOneLine * unit) ||
                (readings > 0 && (reading < ReadingOnOneLine * unit || reading * last < FrequencyOnOneLine * unit));

            if (isTwoLines && hasWider)
            {
                wide = WiderOnTwoLines;
                control = WidthOf(controls, wide);
            }
            double height = (isTwoLines ? TwoLines : OneLine) * unit;
            double strip = Edge * unit + height;

            // `count` cells side by side, the one at `widerAt` `wider` times as wide.
            List<Rect> Row(int count, double top, double width, double wider, int widerAt)
            {
                var cells = new List<Rect>(count);
                double x = Edge * unit;

                for (int i = 0; i < count; i++)
                {
                    double each = i == widerAt ? width * wider : width;
                    cells.Add(new Rect(x, top, each, height));
                    x += each + gap;
                }

                return cells;
            }

            return new ScopePanelLayout(
                new Thickness(0, controls > 0 ? strip : 0, 0, readings > 0 ? strip + UnderAxis * unit : 0),
                Row(controls, Edge * unit, control, wide, widerControl),
                Row(readings, size.Height - strip, reading, last, readings - 1),
                isTwoLines);
        }

        // The widest a kind of trigger's place in "Trigger type" is.
        private const double KindWidth = 26;

        // ###########################################################################################
        // WHERE "Trigger type"'S KINDS STAND IN ITS CELL (owner request, 2026-12-04: "the 3 trigger types should be moved to there") - `count`
        // places side by side at its right, its name left of them, or in its lower half where the name stands over its value: each as wide as
        // there is room for, at most KindWidth, and the kinds together never more than three fifths of a cell with its name beside them.
        // ###########################################################################################
        public static IReadOnlyList<Rect> KindsIn(Rect cell, bool isTwoLines, double unit, int count = 3)
        {
            double inset = 6 * unit;
            double top = isTwoLines ? cell.Center.Y : cell.Y + 4 * unit;
            double height = Math.Max(0, cell.Bottom - 4 * unit - top);
            double width = Math.Max(0, Math.Min(KindWidth * unit, (cell.Width - 2 * inset) / (isTwoLines ? count : count / 0.6)));
            double right = cell.Right - inset;

            return Enumerable.Range(0, count).Select(i => new Rect(right - (count - i) * width, top, width, height)).ToList();
        }

        // Three quarters of their own sizes is the smallest the name and the word are drawn; with less room the name is cut short.
        private const double MostShrunk = 0.75;

        // ###########################################################################################
        // WHERE "Trigger type"'S NAME AND THE WORD FOR THE KIND PICKED STAND IN ITS CELL (owner request, 2026-12-04: "how can we also show the
        // text for it, so it is clear? Can you add this somewhere, so it is always visible?"): on one line the name at the left and the word
        // against the kinds; where every name stands over its value, both on the line over the kinds, the name at the left and the word at
        // the right. `nameWidth` and the rest are their sizes as drawn at full size: both drawn smaller where they must be, to MostShrunk -
        // past that the name is cut short, never the word.
        // ###########################################################################################
        public static TriggerTypeTexts TextsIn(
            Rect cell, bool isTwoLines, double unit, double nameWidth, double nameHeight, double wordWidth, double wordHeight)
        {
            IReadOnlyList<Rect> kinds = KindsIn(cell, isTwoLines, unit);
            double left = cell.X + (isTwoLines ? 5 : 8) * unit;
            double right = isTwoLines ? cell.Right - 5 * unit : kinds[0].Left - 4 * unit;
            double gap = 6 * unit;
            double room = Math.Max(0, right - left);
            double together = nameWidth + gap + wordWidth;
            double scale = Math.Clamp(together > 0 ? (room - gap) / (together - gap) : 1, MostShrunk, 1);
            double middle = isTwoLines ? cell.Y + cell.Height / 4 : cell.Center.Y;

            double wordWide = Math.Min(wordWidth * scale, room);
            var word = new Rect(right - wordWide, middle - wordHeight * scale / 2, wordWide, wordHeight * scale);
            double nameWide = Math.Max(0, Math.Min(nameWidth * scale, word.Left - gap - left));

            return new TriggerTypeTexts(new Rect(left, middle - nameHeight * scale / 2, nameWide, nameHeight * scale), word, scale);
        }
    }
}
