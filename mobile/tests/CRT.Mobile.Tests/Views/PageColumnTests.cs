using Avalonia;
using Avalonia.Controls;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The list and text pages on an iPad's wide screen (version 1.1.0). The first page's column, with
// its title card, is HardwareListPageTests'.
public sealed class PageColumnTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // A page's rows and words keep to a column 672 points wide in the middle of a wide screen - a
    // 13" iPad sideways, an iPad mini upright - and 16 points in from the edges of a phone's, as
    // before; the page's ScrollViewer the whole width either way, its bar at the screen's edge.
    [Theory]
    [InlineData("Boards")]
    [InlineData("Settings")]
    [InlineData("About")]
    [InlineData("Feedback")]
    [InlineData("Licence")]
    public void A_pages_rows_and_words_keep_to_a_column_in_the_middle_of_a_wide_screen(string name)
    {
        UiTest.Run(() =>
        {
            (ContentPage page, PageViewModel model) = this.PageOf(name);
            Window window = UiTest.ShowInPages(page);

            try
            {
                foreach ((double width, double left, double columnWidth) in new[] { (1376.0, 352.0, 672.0), (744.0, 36.0, 672.0), (400.0, 16.0, 368.0) })
                {
                    (window.Width, window.Height) = (width, 900);
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();

                    Control column = page.GetVisualDescendants().OfType<Control>().Single(control => control.Classes.Contains("column"));
                    Rect at = new(column.TranslatePoint(default, window)!.Value, column.Bounds.Size);
                    Assert.Equal(WideScreen.ColumnWidth, column.MaxWidth);
                    Assert.Equal(left, at.Left, precision: 3);
                    Assert.Equal(columnWidth, at.Width, precision: 3);
                    Assert.Equal(width, column.FindAncestorOfType<ScrollViewer>()!.Bounds.Width, precision: 3);
                }
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // A finger drawn up beside the column, on the empty part of a wide screen, scrolls the page as
    // one on its words does.
    [Fact]
    public void A_finger_beside_the_column_scrolls_the_page()
    {
        UiTest.Run(() =>
        {
            var model = new LicenceViewModel(Licences.On(DeviceWords.Apple).Single(licence => licence.Name == ".NET"));
            var page = new LicencePage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                (window.Width, window.Height) = (1376, 900);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                ScrollViewer scroller = page.FindControl<ScrollViewer>("Scroller")!;
                Assert.True(scroller.Extent.Height > scroller.Viewport.Height + 400, "The licence is longer than the screen.");

                var touch = new Touch(window);
                var start = new Point(40, 700);
                var finger = touch.Press(window, start);

                for (int step = 1; step <= 150; step++)
                {
                    touch.Move(window, finger, start - new Vector(0, 2 * step));
                    UiTest.Pass(TimeSpan.FromMilliseconds(10));
                }

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(window, finger, start - new Vector(0, 300));
                Assert.True(scroller.Offset.Y is >= 250 and <= 300, $"The page scrolled {scroller.Offset.Y} under a finger drawn up 300 beside its column.");
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    private (ContentPage Page, PageViewModel Model) PageOf(string name)
    {
        var settings = new PhoneSettings();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);

        switch (name)
        {
            case "Boards":
                var hardware = new HardwareGroup("Commodore 64",
                [
                    new BoardListing { BoardId = Fixtures.BoardId, HardwareName = "Commodore 64", BoardName = "250407 (long board)" },
                ]);
                var boards = new BoardListViewModel(data, new RecordingNavigator(), settings, UsageServer.Off(settings), hardware);
                return (new BoardListPage { DataContext = boards }, boards);

            case "Settings":
                var options = new SettingsViewModel(new RecordingNavigator(), settings, data);
                return (new SettingsPage { DataContext = options }, options);

            case "About":
                var about = new AboutViewModel(new RecordingNavigator());
                return (new AboutPage { DataContext = about }, about);

            case "Feedback":
                var feedback = new FeedbackViewModel(new FeedbackServer().Sender(), settings);
                return (new FeedbackPage { DataContext = feedback }, feedback);

            default:
                var licence = new LicenceViewModel(Licences.On(DeviceWords.Apple).Single(licence => licence.Name == ".NET"));
                return (new LicencePage { DataContext = licence }, licence);
        }
    }
}
