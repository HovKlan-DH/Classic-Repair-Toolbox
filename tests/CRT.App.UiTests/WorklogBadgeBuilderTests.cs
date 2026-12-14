using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.Theming;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// A worklog's "#N" badge - on the "Schematics" tab's schematic image and the "Workbooks" tab's board pane - in the theme it
// is shown in, and through a theme switch (2026-12-14): its category's fill, the "#N" on it, the state's disc and padlock.
// Taken once, a badge kept the colors of the theme it was drawn in, and nothing draws the badges again for a switch.
// Switched by the window's own theme, started in the one the application is NOT in (see WorklogInfoPillBuilderTests).
// ###########################################################################################
[Collection("HeadlessUi")]
public class WorklogBadgeBuilderTests
{
    private static Color ThemeColor(string key, ThemeVariant variant)
    {
        Assert.True(Application.Current!.TryGetResource(key, variant, out object? resource), $"No resource [{key}] in [{variant}]");
        return Assert.IsAssignableFrom<ISolidColorBrush>(resource).Color;
    }

    private static Color ColorOf(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;

    private static Color TextOn(Color fill) => ColorOf(ThemeResources.TextOn(fill));

    [Fact]
    public void A_badge_takes_its_category_and_state_colors_in_the_theme_it_is_shown_in_and_follows_a_switch()
    {
        UiTest.Run(() =>
        {
            Border badge = WorklogBadgeBuilder.Build(new WorklogEntryRecord { Id = 7, Category = "Issue", State = "Closed" });

            var content = Assert.IsType<StackPanel>(badge.Child);
            var idText = Assert.IsType<TextBlock>(content.Children[0]);
            var disc = Assert.IsType<Border>(content.Children[1]);
            var padlock = Assert.IsType<TextBlock>(disc.Child);

            ThemeVariant application = Application.Current!.ActualThemeVariant;
            ThemeVariant other = application == ThemeVariant.Dark ? ThemeVariant.Light : ThemeVariant.Dark;
            Assert.NotEqual(ThemeColor("Worklog_Category_Issue", application), ThemeColor("Worklog_Category_Issue", other));

            // Not shown yet: the theme CRT is in, as the badge always had.
            Assert.Equal(ThemeColor("Worklog_Category_Issue", application), ColorOf(badge.Background));

            var window = new Window { Content = badge, RequestedThemeVariant = other };
            window.Show();

            try
            {
                foreach (ThemeVariant variant in new[] { other, application, other })
                {
                    window.RequestedThemeVariant = variant;
                    Dispatcher.UIThread.RunJobs();

                    Color category = ThemeColor("Worklog_Category_Issue", variant);
                    Color state = ThemeColor("Worklog_Status_Closed", variant);

                    Assert.Equal(category, ColorOf(badge.Background));
                    Assert.Equal(TextOn(category), ColorOf(idText.Foreground));
                    Assert.Equal(TextOn(state), ColorOf(disc.Background));
                    Assert.Equal(state, ColorOf(padlock.Foreground));
                }

                // The words on the fill change with it where the two themes need it: white on the light theme's Issue, black on
                // the dark theme's (ThemeResourcesTests holds the rule).
                Assert.NotEqual(TextOn(ThemeColor("Worklog_Category_Issue", ThemeVariant.Light)), TextOn(ThemeColor("Worklog_Category_Issue", ThemeVariant.Dark)));
            }
            finally
            {
                window.Close();
            }
        });
    }
}
