using System.Globalization;

namespace Handlers.DataHandling
{
    // ###########################################################################################
    // A BAR CHART OF A COUNT PER DAY - every number of one, so whatever draws it only draws. Two draw it: the "Maintainer" tab's
    // graph of a board's views per day (owner request, 2026-10-09; CRT.App's ViewsChartGeometry hands these on as Avalonia's
    // rectangles) and the website's "All collections", its collections shared per day (owner request, 2026-11-29: "some graphs
    // showing created collections per day - which will of course be none or nearly none in the beginning"; CRT.Server's
    // CollectionChart, as SVG).
    //
    // One bar per UTC day of the range, a day with nothing in it drawn at 0, never left out, or the time axis would lie. Bars are
    // at most 24px wide with a 2px gap where the room allows; the scale's top is a round number with at most four steps under it;
    // the dates along the bottom never touch.
    // ###########################################################################################
    public static class DailyBarChart
    {
        public const double MaxBarWidth = 24;

        public const double BarGap = 2;

        // The ranges offered, in days - the first is where a chart starts.
        public static readonly IReadOnlyList<int> Ranges = [30, 90, 365];

        // The last `count` UTC days up to and including `today`, oldest first.
        public static IReadOnlyList<DateOnly> DaysUpTo(DateOnly today, int count) =>
            Enumerable.Range(0, Math.Max(0, count)).Select(index => today.AddDays(index - (count - 1))).ToList();

        // ###########################################################################################
        // The scale: its top and the round numbers on it, from 0 - a step of 1, 2 or 5 times a power of ten, the smallest that
        // reaches `max` in four steps. With nothing at all, 0 to 1.
        // ###########################################################################################
        public static (int Top, IReadOnlyList<int> Ticks) Scale(int max)
        {
            if (max <= 0)
                return (1, [0, 1]);

            long step = DailyBarChart.RoundSteps().First(candidate => candidate * 4 >= max);
            int top = (int)(((max + step - 1) / step) * step);

            return (top, Enumerable.Range(0, (int)(top / step) + 1).Select(index => (int)(index * step)).ToList());
        }

        // 1, 2, 5, 10, 20, 50, 100, ...
        private static IEnumerable<long> RoundSteps()
        {
            for (long power = 1; power <= long.MaxValue / 50; power *= 10)
            {
                yield return power;
                yield return 2 * power;
                yield return 5 * power;
            }
        }

        // The width of one day's column in a plot `plotWidth` wide.
        public static double SlotWidth(int count, double plotWidth) => count <= 0 ? 0 : plotWidth / count;

        // ###########################################################################################
        // Each day's bar, standing on the plot's bottom edge - centred in its column, at most MaxBarWidth wide, with BarGap of air
        // beside it while the column is wide enough to spare it. A day at 0 has a bar of no height.
        // ###########################################################################################
        public static IReadOnlyList<ChartBar> Bars(IReadOnlyList<int> values, ChartPlot plot, int top)
        {
            ArgumentNullException.ThrowIfNull(values);

            double slot = DailyBarChart.SlotWidth(values.Count, plot.Width);
            double gap = slot >= 3 * DailyBarChart.BarGap ? DailyBarChart.BarGap : slot >= 2 ? 1 : 0;
            double width = Math.Max(Math.Min(slot, 1), Math.Min(DailyBarChart.MaxBarWidth, slot - gap));

            return values
                .Select((value, index) =>
                {
                    double height = top <= 0 ? 0 : Math.Clamp(value / (double)top, 0, 1) * plot.Height;
                    double x = plot.X + (index * slot) + ((slot - width) / 2);

                    return new ChartBar(x, plot.Bottom - height, width, height);
                })
                .ToList();
        }

        // ###########################################################################################
        // The days whose dates are written under the axis: the first and the last, and as many evenly between as fit with
        // `labelWidth` each and some air - never two labels touching.
        // ###########################################################################################
        public static IReadOnlyList<int> LabelledDays(int count, double plotWidth, double labelWidth)
        {
            if (count <= 0)
                return [];

            if (count == 1)
                return [0];

            int fit = (int)Math.Floor(plotWidth / Math.Max(1, labelWidth + 16));
            int labels = Math.Clamp(fit, 2, Math.Min(count, 7));

            return Enumerable.Range(0, labels)
                .Select(index => (int)Math.Round(index * (count - 1) / (double)(labels - 1)))
                .Distinct()
                .ToList();
        }

        // A day as CRT writes dates elsewhere, with its weekday: "2026-October-9 (Friday)". UTC days, so no time zone moves them.
        public static string DayWords(DateOnly day) =>
            $"{day.ToString("yyyy-MMMM-d", CultureInfo.InvariantCulture)} ({day.DayOfWeek})";

        // A date under the axis: "9 Oct".
        public static string AxisDate(DateOnly day) => day.ToString("d MMM", CultureInfo.InvariantCulture);

        // "1 view", "1,250 views" - a count as the readout says it.
        public static string Counted(int count, string one, string many) =>
            count == 1 ? $"1 {one}" : $"{count.ToString("N0", CultureInfo.InvariantCulture)} {many}";
    }

    // The plot's area: its left edge, top, width and height.
    public readonly record struct ChartPlot(double X, double Y, double Width, double Height)
    {
        public double Bottom => this.Y + this.Height;

        public double Right => this.X + this.Width;
    }

    // One day's bar: its left edge, top, width and height.
    public readonly record struct ChartBar(double X, double Y, double Width, double Height)
    {
        public double Bottom => this.Y + this.Height;

        public double Right => this.X + this.Width;
    }
}
