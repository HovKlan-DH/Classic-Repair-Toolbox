using System.Globalization;
using System.Text;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // "ALL COLLECTIONS"' CHART OF NEW COLLECTIONS PER DAY (owner request, 2026-11-29: "Maybe also some graphs showing created
    // collections per day - which will of course be none or nearly none in the beginning"): one bar per UTC day of the range,
    // a collection counted on the day it was first shared - a deleted one too - drawn as SVG in the page itself, so it needs no
    // script and no picture from anywhere. Every number of it is CRT.Data's DailyBarChart, as the "Maintainer" tab's graph of a
    // board's views per day is: the same scale, bars and dates.
    //
    // Each day is a group with its whole column under the pointer (`hit`) and its words as the group's <title> - the browser's
    // own tooltip, "2026-November-29 (Sunday) - 3 new collections" - so a day with none can be pointed at too. Drawn by CLASSES
    // alone, which the page's one style block colours (CollectionPages.Css): the Content-Security-Policy allows no style
    // attribute. Nothing anybody typed is in it.
    // ###########################################################################################
    public static class CollectionChart
    {
        public const double Width = 1100;

        public const double Height = 220;

        // Room on the left for the scale's numbers, under the plot for the dates.
        public static readonly ChartPlot Plot = new(44, 12, CollectionChart.Width - 44 - 12, CollectionChart.Height - 12 - 30);

        // A date under the axis at the chart's 12 units: "30 Sep" is some 40 wide.
        private const double DateWidth = 40;

        public static string Svg(IReadOnlyList<CollectionsOnDay> days)
        {
            ArgumentNullException.ThrowIfNull(days);

            ChartPlot plot = CollectionChart.Plot;
            int total = days.Sum(day => day.Count);
            (int top, IReadOnlyList<int> levels) = DailyBarChart.Scale(days.Count == 0 ? 0 : days.Max(day => day.Count));
            IReadOnlyList<ChartBar> bars = DailyBarChart.Bars(days.Select(day => day.Count).ToList(), plot, top);
            double slot = DailyBarChart.SlotWidth(days.Count, plot.Width);

            string label = $"New collections per day, the last {days.Count} days: {DailyBarChart.Counted(total, "new collection", "new collections")}";

            var svg = new StringBuilder(
                $"<svg class=\"chart\" viewBox=\"0 0 {N(CollectionChart.Width)} {N(CollectionChart.Height)}\" role=\"img\" aria-label=\"{label}\">");

            // The scale: hairlines across, their numbers on the left, the line at 0 a step darker.
            foreach (int level in levels)
            {
                double y = Math.Round(plot.Bottom - (level / (double)top * plot.Height)) + 0.5;
                string line = level == 0 ? "axis" : "gridline";

                svg.Append($"<line class=\"{line}\" x1=\"{N(plot.X)}\" y1=\"{N(y)}\" x2=\"{N(plot.Right)}\" y2=\"{N(y)}\"/>")
                    .Append($"<text class=\"level\" x=\"{N(plot.X - 8)}\" y=\"{N(y + 4)}\" text-anchor=\"end\">{level.ToString("N0", CultureInfo.InvariantCulture)}</text>");
            }

            for (int index = 0; index < days.Count; index++)
            {
                ChartBar bar = bars[index];

                svg.Append("<g class=\"day\">")
                    .Append($"<title>{CollectionChart.DayText(days[index])}</title>")
                    .Append($"<rect class=\"hit\" x=\"{N(plot.X + (index * slot))}\" y=\"{N(plot.Y)}\" width=\"{N(slot)}\" height=\"{N(plot.Height)}\"/>");

                if (bar.Height > 0)
                    svg.Append($"<path class=\"bar\" d=\"{CollectionChart.BarPath(bar)}\"/>");

                svg.Append("</g>");
            }

            // The dates along the bottom, never touching - the first and the last always.
            foreach (int index in DailyBarChart.LabelledDays(days.Count, plot.Width, CollectionChart.DateWidth))
            {
                double centre = plot.X + (index * slot) + (slot / 2);
                double x = Math.Clamp(centre, plot.X + (CollectionChart.DateWidth / 2), plot.Right - (CollectionChart.DateWidth / 2));

                svg.Append($"<text class=\"date\" x=\"{N(x)}\" y=\"{N(plot.Bottom + 20)}\" text-anchor=\"middle\">{DailyBarChart.AxisDate(days[index].Day)}</text>");
            }

            return svg.Append("</svg>").ToString();
        }

        // The words a day is pointed at with: "2026-November-29 (Sunday) - 3 new collections".
        public static string DayText(CollectionsOnDay day) =>
            $"{DailyBarChart.DayWords(day.Day)} - {DailyBarChart.Counted(day.Count, "new collection", "new collections")}";

        // A bar with its top corners rounded where it is wide and tall enough to show it, square on the baseline.
        public static string BarPath(ChartBar bar)
        {
            double radius = Math.Min(4, Math.Min(bar.Width / 2, bar.Height));

            if (radius < 1)
                return $"M{N(bar.X)},{N(bar.Bottom)}V{N(bar.Y)}H{N(bar.Right)}V{N(bar.Bottom)}Z";

            return $"M{N(bar.X)},{N(bar.Bottom)}V{N(bar.Y + radius)}" +
                   $"A{N(radius)},{N(radius)} 0 0 1 {N(bar.X + radius)},{N(bar.Y)}" +
                   $"H{N(bar.Right - radius)}" +
                   $"A{N(radius)},{N(radius)} 0 0 1 {N(bar.Right)},{N(bar.Y + radius)}" +
                   $"V{N(bar.Bottom)}Z";
        }

        // A number as SVG takes it, whatever the culture: "12.5".
        private static string N(double value) => Math.Round(value, 2).ToString("0.##", CultureInfo.InvariantCulture);
    }
}
