using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Tabs.TabSchematics;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// The worklogs' marked areas drawn on a schematic image - the "Schematics" tab's and the "Workbooks" tab's board pane - in the
// theme the overlay is in, and through a theme switch (2026-12-14): an entry carries its category, and its color is looked up
// as it is drawn. Handed a color, the overlay kept the theme it was looked up in. Switched by the window's own theme, started in
// the one the application is NOT in (see WorklogInfoPillBuilderTests).
// ###########################################################################################
[Collection("HeadlessUi")]
public class WorklogEntriesOverlayTests
{
    private static Color ThemeColor(string key, ThemeVariant variant)
    {
        Assert.True(Application.Current!.TryGetResource(key, variant, out object? resource), $"No resource [{key}] in [{variant}]");
        return Assert.IsAssignableFrom<ISolidColorBrush>(resource).Color;
    }

    [Fact]
    public void An_area_is_drawn_in_its_categorys_color_of_the_theme_the_overlay_is_in()
    {
        UiTest.Run(() =>
        {
            var issue = new WorklogEntriesOverlay.Entry(new Rect(0, 0, 10, 10), "Issue", 1);
            var unknown = new WorklogEntriesOverlay.Entry(new Rect(20, 20, 10, 10), "Sticky", 2);
            var overlay = new WorklogEntriesOverlay { Entries = new[] { issue, unknown }, BitmapPixelSize = new PixelSize(100, 100) };

            ThemeVariant application = Application.Current!.ActualThemeVariant;
            ThemeVariant other = application == ThemeVariant.Dark ? ThemeVariant.Light : ThemeVariant.Dark;
            Assert.NotEqual(ThemeColor("Worklog_Category_Issue", application), ThemeColor("Worklog_Category_Issue", other));

            var window = new Window { Width = 200, Height = 200, Content = overlay, RequestedThemeVariant = other };
            window.Show();

            try
            {
                foreach (ThemeVariant variant in new[] { other, application, other })
                {
                    window.RequestedThemeVariant = variant;
                    Dispatcher.UIThread.RunJobs();

                    Assert.Equal(ThemeColor("Worklog_Category_Issue", variant), overlay.ColorOf(issue));

                    // A category CRT does not know is IndianRed, as every worklog color always was.
                    Assert.Equal(Colors.IndianRed, overlay.ColorOf(unknown));
                }
            }
            finally
            {
                window.Close();
            }
        });
    }
}
