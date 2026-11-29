using Avalonia;
using Handlers.DataHandling;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Handlers.Geometry
{
    // ###########################################################################################
    // THE STATISTICS VIEW'S GRAPH OF VIEWS PER DAY (owner request, 2026-10-09: "please create a graph
    // for showing usage of board per day. Hovering a day with mouse should show day and number of
    // usage") - its days, rectangles and words, so BoardViewsChart only draws. The scale, the bars'
    // widths and the dates along the axis are CRT.Data's DailyBarChart, which the website's chart of
    // collections shared per day draws by too; this hands them on as Avalonia's rectangles.
    //
    // One bar per UTC day, the server's days (BoardViewStatistics.Daily lists only days WITH a view;
    // the rest are drawn at 0, never left out, or the time axis would lie). A day is found by its whole
    // column, not only its bar, so a day with no views can be pointed at too.
    // ###########################################################################################
    internal static class ViewsChartGeometry
    {
        // ###########################################################################################
        // The last `count` UTC days up to and including `today`, oldest first, each with its views -
        // 0 for a day the server did not list.
        // ###########################################################################################
        public static IReadOnlyList<BoardViewDay> Days(IEnumerable<BoardViewDay>? daily, DateOnly today, int count)
        {
            var views = new Dictionary<DateOnly, int>();

            foreach (BoardViewDay day in daily ?? [])
                views[day.Day] = views.GetValueOrDefault(day.Day) + Math.Max(0, day.Views);

            return DailyBarChart.DaysUpTo(today, count).Select(day => new BoardViewDay(day, views.GetValueOrDefault(day))).ToList();
        }

        // The width of one day's column.
        public static double SlotWidth(int count, Rect plot) => DailyBarChart.SlotWidth(count, plot.Width);

        // Each day's bar, standing on the plot's bottom edge (DailyBarChart.Bars).
        public static IReadOnlyList<Rect> Bars(IReadOnlyList<int> values, Rect plot, int top) =>
            DailyBarChart.Bars(values, new ChartPlot(plot.X, plot.Y, plot.Width, plot.Height), top)
                .Select(bar => new Rect(bar.X, bar.Y, bar.Width, bar.Height))
                .ToList();

        // The day whose column `x` is in, or -1 outside the plot.
        public static int DayAt(double x, int count, Rect plot)
        {
            if (count <= 0 || x < plot.X || x >= plot.Right)
                return -1;

            return Math.Clamp((int)((x - plot.X) / ViewsChartGeometry.SlotWidth(count, plot)), 0, count - 1);
        }

        // ###########################################################################################
        // The words a day is shown with, as the rest of CRT writes dates: "2026-October-9 (Friday) -
        // 7 views". UTC days, so no time zone moves them.
        // ###########################################################################################
        public static string DayText(BoardViewDay day) =>
            $"{DailyBarChart.DayWords(day.Day)} - {DailyBarChart.Counted(day.Views, "view", "views")}";
    }
}
