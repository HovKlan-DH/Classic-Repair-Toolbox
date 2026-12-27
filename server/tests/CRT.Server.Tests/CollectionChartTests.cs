using System.Text.RegularExpressions;
using CRT.Server.Handlers.Collections;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // "All collections"' chart of new collections per day (CollectionChart) - owner request, 2026-11-29: "some graphs showing
    // created collections per day - which will of course be none or nearly none in the beginning". Its numbers are DailyBarChart's
    // (tested in CRT.Data.Tests); this holds what the SVG says and that it obeys the page's Content-Security-Policy.
    // ###########################################################################################
    public sealed class CollectionChartTests
    {
        private static readonly DateOnly Today = new(2026, 11, 29);

        private static IReadOnlyList<CollectionsOnDay> Days(int range, params CollectionsOnDay[] counted) =>
            CollectionListFlows.PerDay(counted, Today, range);

        private static int Count(string svg, string what) => Regex.Count(svg, Regex.Escape(what));

        // Every day of the range is a column that can be pointed at, saying its day and count - a day with none too, though it
        // has no bar.
        [Fact]
        public void Every_day_is_a_column_saying_its_day_and_count_and_only_a_day_with_any_has_a_bar()
        {
            string svg = CollectionChart.Svg(Days(30, new(Today.AddDays(-1), 3), new(Today, 1)));

            Assert.Equal(30, Count(svg, "<g class=\"day\">"));
            Assert.Equal(30, Count(svg, "<rect class=\"hit\""));
            Assert.Equal(2, Count(svg, "<path class=\"bar\""));
            Assert.Contains("<title>2026-November-28 (Saturday) - 3 new collections</title>", svg, StringComparison.Ordinal);
            Assert.Contains("<title>2026-November-29 (Sunday) - 1 new collection</title>", svg, StringComparison.Ordinal);
            Assert.Contains("<title>2026-October-31 (Saturday) - 0 new collections</title>", svg, StringComparison.Ordinal);
            Assert.Contains("aria-label=\"New collections per day, the last 30 days: 4 new collections\"", svg, StringComparison.Ordinal);
        }

        // The scale rises in round steps to just above the busiest day, the dates along the bottom include both ends.
        [Fact]
        public void The_scale_and_the_dates_are_written_along_the_axes()
        {
            string svg = CollectionChart.Svg(Days(30, new CollectionsOnDay(Today, 7)));

            foreach (int tick in new[] { 0, 2, 4, 6, 8 })
                Assert.Contains($"text-anchor=\"end\">{tick}</text>", svg, StringComparison.Ordinal);

            Assert.Equal(1, Count(svg, "<line class=\"axis\""));
            Assert.Equal(4, Count(svg, "<line class=\"gridline\""));
            Assert.Contains(">31 Oct</text>", svg, StringComparison.Ordinal);
            Assert.Contains(">29 Nov</text>", svg, StringComparison.Ordinal);
        }

        // In the beginning there will be none: an empty chart still has its days and its scale, 0 to 1.
        [Fact]
        public void A_range_with_none_still_draws_its_days_and_its_scale()
        {
            string svg = CollectionChart.Svg(Days(365));

            Assert.Equal(365, Count(svg, "<g class=\"day\">"));
            Assert.Equal(0, Count(svg, "class=\"bar\""));
            Assert.Contains("text-anchor=\"end\">1</text>", svg, StringComparison.Ordinal);
        }

        // The page allows no style but its own block (CollectionPages.ContentSecurityPolicy) - the chart is drawn by classes alone,
        // and its numbers are written as SVG reads them whatever the culture.
        [Fact]
        public void The_chart_has_no_style_attribute_and_its_numbers_are_culture_free()
        {
            System.Globalization.CultureInfo before = System.Globalization.CultureInfo.CurrentCulture;

            try
            {
                System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("da-DK");

                string svg = CollectionChart.Svg(Days(90, new CollectionsOnDay(Today, 1234)));

                Assert.DoesNotContain("style=", svg, StringComparison.Ordinal);
                Assert.Matches("viewBox=\"0 0 1100 220\"", svg);
                Assert.DoesNotMatch("[xy]=\"\\d+,\\d", svg);
                Assert.Contains("text-anchor=\"end\">1,500</text>", svg, StringComparison.Ordinal);
            }
            finally
            {
                System.Globalization.CultureInfo.CurrentCulture = before;
            }
        }

        // A bar wide and tall enough has its top corners rounded and stands square on the baseline; a thin one is a plain box.
        [Fact]
        public void A_bar_is_rounded_on_top_where_it_can_be_and_square_on_the_baseline()
        {
            Assert.Equal("M10,100V24A4,4 0 0 1 14,20H30A4,4 0 0 1 34,24V100Z", CollectionChart.BarPath(new ChartBar(10, 20, 24, 80)));
            Assert.Equal("M10,100V99.5H11V100Z", CollectionChart.BarPath(new ChartBar(10, 99.5, 1, 0.5)));
        }
    }
}
