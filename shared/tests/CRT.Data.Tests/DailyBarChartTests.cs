using Handlers.DataHandling;

namespace CRT.Data.Tests
{
    // ###########################################################################################
    // A bar chart of a count per day (DailyBarChart) - the "Maintainer" tab's views per day and the website's collections shared
    // per day both draw by it, so a rule changed here changes both.
    // ###########################################################################################
    public sealed class DailyBarChartTests
    {
        private static readonly DateOnly Today = new(2026, 10, 9);

        // Every day of the range, oldest first and today last - a day with nothing in it is a day too.
        [Fact]
        public void The_days_of_a_range_end_today_oldest_first()
        {
            Assert.Equal([Today.AddDays(-2), Today.AddDays(-1), Today], DailyBarChart.DaysUpTo(Today, 3));
            Assert.Equal(365, DailyBarChart.DaysUpTo(Today, 365).Count);
            Assert.Empty(DailyBarChart.DaysUpTo(Today, 0));
        }

        // The scale's top is a round number, with at most four steps of 1, 2 or 5 times a power of ten.
        [Theory]
        [InlineData(0, 1, new[] { 0, 1 })]
        [InlineData(1, 1, new[] { 0, 1 })]
        [InlineData(3, 3, new[] { 0, 1, 2, 3 })]
        [InlineData(7, 8, new[] { 0, 2, 4, 6, 8 })]
        [InlineData(20, 20, new[] { 0, 5, 10, 15, 20 })]
        [InlineData(120, 150, new[] { 0, 50, 100, 150 })]
        [InlineData(1234, 1500, new[] { 0, 500, 1000, 1500 })]
        public void The_scale_rises_in_round_steps_to_just_above_the_busiest_day(int max, int top, int[] ticks)
        {
            (int actualTop, IReadOnlyList<int> actualTicks) = DailyBarChart.Scale(max);

            Assert.Equal(top, actualTop);
            Assert.Equal(ticks, actualTicks);
        }

        // ###########################################################################################
        // Bars stand on the bottom edge, as tall as their share of the top, centred in their column - at most 24px wide with 2px of
        // air beside them while the column can spare it, and never wider than their column.
        // ###########################################################################################
        [Fact]
        public void Bars_stand_on_the_baseline_centred_at_most_24px_wide()
        {
            var plot = new ChartPlot(40, 10, 300, 100);

            IReadOnlyList<ChartBar> bars = DailyBarChart.Bars([0, 5, 10], plot, top: 10);

            Assert.All(bars, bar => Assert.Equal(DailyBarChart.MaxBarWidth, bar.Width));
            Assert.All(bars, bar => Assert.Equal(plot.Bottom, bar.Bottom, precision: 6));
            Assert.Equal([0d, 50d, 100d], bars.Select(bar => bar.Height));
            Assert.Equal(40 + 50 - 12, bars[0].X, precision: 6);

            IReadOnlyList<ChartBar> year = DailyBarChart.Bars(Enumerable.Repeat(1, 365).ToList(), new ChartPlot(0, 0, 600, 100), 1);

            Assert.All(year, bar => Assert.InRange(bar.Width, 0.5, 600 / 365d));
            Assert.All(year.Zip(year.Skip(1)), pair => Assert.True(pair.First.Right <= pair.Second.X + 1e-9));
        }

        // The dates along the bottom: the first and the last day always, and as many evenly between as fit without touching.
        [Fact]
        public void The_dates_along_the_axis_include_both_ends_and_never_crowd()
        {
            Assert.Equal([0, 29], DailyBarChart.LabelledDays(30, 120, 40));
            Assert.Equal([0, 6, 12, 17, 23, 29], DailyBarChart.LabelledDays(30, 340, 40));
            Assert.Equal(7, DailyBarChart.LabelledDays(365, 2000, 40).Count);
            Assert.Equal([0], DailyBarChart.LabelledDays(1, 300, 40));
            Assert.Empty(DailyBarChart.LabelledDays(0, 300, 40));
        }

        [Fact]
        public void A_day_and_a_count_are_written_as_CRT_writes_them_elsewhere()
        {
            Assert.Equal("2026-October-9 (Friday)", DailyBarChart.DayWords(Today));
            Assert.Equal("9 Oct", DailyBarChart.AxisDate(Today));
            Assert.Equal("1 view", DailyBarChart.Counted(1, "view", "views"));
            Assert.Equal("0 views", DailyBarChart.Counted(0, "view", "views"));
            Assert.Equal("1,250 views", DailyBarChart.Counted(1250, "view", "views"));
        }
    }
}
