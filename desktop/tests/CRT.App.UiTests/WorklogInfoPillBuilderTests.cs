using Avalonia;
using Avalonia.Controls;
using Avalonia.LogicalTree;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Theming;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// WorklogInfoPillBuilder's pills in the theme they are shown in, and through a theme switch (2026-12-14). Each color was taken
// once as the pill was built, and nothing builds the worklog bar's drop-downs or the "Workbooks" tab again for a switch, so the
// pills kept the theme they were made in. What each pill LOOKS like is held by WorkbooksSummaryAndPillsTests.
//
// Switched by the window's own theme - never the application's, which no test may change - and started in the theme the
// application is NOT in, so a color taken from the application's theme cannot pass for the window's.
// ###########################################################################################
[Collection("HeadlessUi")]
public class WorklogInfoPillBuilderTests
{
    private static Color ThemeColor(string key, ThemeVariant variant)
    {
        Assert.True(Application.Current!.TryGetResource(key, variant, out object? resource), $"No resource [{key}] in [{variant}]");
        return Assert.IsAssignableFrom<ISolidColorBrush>(resource).Color;
    }

    private static Color ColorOf(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;

    [Fact]
    public void Every_pill_takes_the_colors_of_the_theme_it_is_shown_in_and_follows_a_switch()
    {
        UiTest.Run(() =>
        {
            // The workbooks tab's top line keeps one pill of its own, restyled (ApplyStatePillVisual).
            var topLineGlyph = new TextBlock();
            var topLineLabel = new TextBlock();
            var topLine = new Border { Child = new StackPanel { Children = { topLineGlyph, topLineLabel } } };
            WorklogInfoPillBuilder.ApplyStatePillVisual(topLine, topLineGlyph, topLineLabel, "Open");

            // Each pill with the theme key its edge and words are painted in.
            var pills = new (Border Pill, string Key)[]
            {
                (WorklogInfoPillBuilder.BuildStatePill("Closed"), "Worklog_Status_Closed"),
                (WorklogInfoPillBuilder.BuildStatePill("Open", count: 2), "Worklog_Status_Open"),
                (WorklogInfoPillBuilder.BuildCategoryChip("Issue"), "Worklog_Category_Issue"),
                (WorklogInfoPillBuilder.BuildCategoryChip("Cosmetic", count: 0), "Workbooks_ZeroCount_Fg"),
                (WorklogInfoPillBuilder.BuildDeviceStatusPill(OwnedDeviceStatus.Working), OwnedDeviceStatus.ColourKeyOf(OwnedDeviceStatus.Working)),
                (WorklogInfoPillBuilder.BuildCountPill(3), "Workbooks_Muted_Fg"),
                (WorklogInfoPillBuilder.BuildDeviceNamePill("My C64"), "Workbooks_Muted_Fg"),
                (topLine, "Worklog_Status_Open"),
            };

            ThemeVariant application = Application.Current!.ActualThemeVariant;
            ThemeVariant other = application == ThemeVariant.Dark ? ThemeVariant.Light : ThemeVariant.Dark;

            // So a pill showing the application's theme cannot pass for the window's.
            Assert.NotEqual(ThemeColor("Form_Bg", application), ThemeColor("Form_Bg", other));
            Assert.NotEqual(ThemeColor("Worklog_Status_Closed", application), ThemeColor("Worklog_Status_Closed", other));
            Assert.NotEqual(ThemeColor("Worklog_Category_Issue", application), ThemeColor("Worklog_Category_Issue", other));

            var panel = new StackPanel();
            foreach (var (pill, _) in pills)
                panel.Children.Add(pill);

            var window = new Window { Width = 400, Height = 400, Content = panel, RequestedThemeVariant = other };
            window.Show();

            try
            {
                foreach (ThemeVariant variant in new[] { other, application, other })
                {
                    window.RequestedThemeVariant = variant;
                    Dispatcher.UIThread.RunJobs();

                    foreach (var (pill, key) in pills)
                    {
                        Assert.Equal(ThemeColor("Form_Bg", variant), ColorOf(pill.Background));
                        Assert.Equal(ThemeColor(key, variant), ColorOf(pill.BorderBrush));

                        var words = pill.GetLogicalDescendants().OfType<TextBlock>().ToList();
                        Assert.NotEmpty(words);
                        Assert.All(words, block => Assert.Equal(ThemeColor(key, variant), ColorOf(block.Foreground)));
                    }
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A category CRT does not know reads IndianRed, as every worklog color always has - shown or not.
    [Fact]
    public void A_category_CRT_does_not_know_is_IndianRed()
    {
        UiTest.Run(() =>
        {
            Border chip = WorklogInfoPillBuilder.BuildCategoryChip("Sticky");
            Assert.Equal(Colors.IndianRed, ColorOf(chip.BorderBrush));

            var window = new Window { Content = chip };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                Assert.Equal(Colors.IndianRed, ColorOf(chip.BorderBrush));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The keys are spelt once: a category's and a state's, Closed by WorklogManager.IsResolvedState - anything else is open.
    [Theory]
    [InlineData("Closed", "Worklog_Status_Closed")]
    [InlineData(" closed ", "Worklog_Status_Closed")]
    [InlineData("Open", "Worklog_Status_Open")]
    [InlineData("Whatever comes next", "Worklog_Status_Open")]
    [InlineData(null, "Worklog_Status_Open")]
    public void A_states_color_key_is_closed_only_for_a_closed_state(string? state, string expected) =>
        Assert.Equal(expected, WorklogInfoPillBuilder.StateColorKey(state));

    [Fact]
    public void A_categorys_color_key_names_the_category() =>
        Assert.Equal("Worklog_Category_Cosmetic", WorklogInfoPillBuilder.CategoryColorKey("Cosmetic"));
}
