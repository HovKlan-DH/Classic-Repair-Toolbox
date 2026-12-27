using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The first page: a card with the app's icon and name at the top, the list of hardware under it,
// and Settings under that. Its pull to refresh and its notice when offline are in MainViewTests
// and AppTests too.
public sealed class HardwareListPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // No navigation bar (owner's choice, 2026-12-15): at the top, a card with the app's icon and,
    // beside it, its name - on one line (owner requests, 2026-12-15), made smaller rather than
    // wrapped on a narrow iPhone - what the app is and how much the list holds; right of an iPad's
    // window controls. No gear button: Settings is a section under the computers, its row like theirs,
    // there before the list has come too. On an iPad's wide screen, the card in the page's column
    // in the middle (version 1.1.0): 672 wide, its left edge moved right only where the window
    // controls reach past the column.
    [Theory]
    [InlineData(375, 0, 16, 359)]
    [InlineData(320, 70, 86, 304)]
    [InlineData(820, 0, 74, 746)]
    [InlineData(1000, 66, 164, 836)]
    [InlineData(750, 66, 82, 711)]
    public void The_title_card_is_at_the_top_and_settings_a_section_under_the_computers(double width, double controls, double left, double right)
    {
        UiTest.Run(() =>
        {
            WindowControls.Width = () => controls;
            (Window window, MainView main) = this.Start(this.server.ClientCachingIn(this.cache.Path), width);

            try
            {
                var page = Assert.IsType<HardwareListPage>(main.CurrentPage);
                var list = (HardwareListViewModel)page.DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                window.UpdateLayout();

                Assert.False(HardwareListPageTests.Bar(main).IsEffectivelyVisible);
                Assert.DoesNotContain(page.GetVisualDescendants().OfType<PathIcon>(), icon => icon.IsEffectivelyVisible);

                Border card = page.FindControl<Border>("TitleCard")!;
                Image icon = page.FindControl<Image>("AppIcon")!;
                TextBlock name = page.FindControl<TextBlock>("AppName")!;
                Assert.NotNull(icon.Source);
                Assert.Equal("Classic Repair Toolbox", name.Text);
                Assert.Equal("2 computers  ·  3 boards", page.FindControl<TextBlock>("Counts")!.Text);

                Rect cardAt = HardwareListPageTests.OnScreen(card, window);
                Rect iconAt = HardwareListPageTests.OnScreen(icon, window);
                Rect nameAt = HardwareListPageTests.OnScreen(name, window);

                // The card at the top, right of the window controls.
                Assert.Equal(8, cardAt.Top, precision: 3);
                Assert.Equal(left, cardAt.Left, precision: 3);
                Assert.Equal(right, cardAt.Right, precision: 3);

                // The icon at the card's edge, the name beside it: on one line, at its own size where
                // there is room and smaller where there is not, never wrapped, and whole in the card.
                Assert.Equal(new Size(84, 84), iconAt.Size);
                Assert.Equal(cardAt.Left + 16, iconAt.Left, precision: 3);
                Assert.Equal(iconAt.Right + 16, nameAt.Left, precision: 3);
                Assert.Single(name.TextLayout.TextLines);
                double scale = nameAt.Width / name.Bounds.Width;

                if (width >= 800)
                    Assert.Equal(1, scale, precision: 3);
                else
                    Assert.InRange(scale, 0.1, 1.0001);

                Assert.True(nameAt.Right <= cardAt.Right - 16 + 0.5, $"The name ends at {nameAt.Right}, past the card's inside at {cardAt.Right - 16}.");
                Assert.True(nameAt.Top >= cardAt.Top + 16 - 0.5, $"The name starts at {nameAt.Top}, above the card's inside at {cardAt.Top + 16}.");

                // Settings, the feedback and About under the computers, under a heading of their
                // own, rows like theirs with no text under them, one under the other in a card of
                // their own - a line between them, none under the last (owner requests, 2026-12-15).
                List<Button> computers = HardwareListPageTests.Rows(page);
                List<Button> more = [.. new[] { "SettingsRow", "FeedbackRow", "AboutRow" }.Select(name => page.FindControl<Button>(name)!)];
                TextBlock heading = page.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "More" && text.Classes.Contains("heading"));
                Rect lastComputerAt = HardwareListPageTests.OnScreen(computers[^1], window);
                Rect headingAt = HardwareListPageTests.OnScreen(heading, window);
                Assert.True(headingAt.Top > lastComputerAt.Bottom, $"The heading is at {headingAt.Top}, over the last computer ending at {lastComputerAt.Bottom}.");

                // The list in the card's column: ending where the card ends, and starting where it
                // starts but where the window controls moved the card.
                Assert.Equal(cardAt.Right, lastComputerAt.Right, precision: 3);
                Assert.Equal(controls == 0 ? cardAt.Left : Math.Max(16, (width - WideScreen.ColumnWidth) / 2), lastComputerAt.Left, precision: 3);
                Assert.True(HardwareListPageTests.OnScreen(more[0], window).Top > headingAt.Bottom, "The first row is over its heading.");

                for (int row = 0; row < more.Count; row++)
                {
                    Rect at = HardwareListPageTests.OnScreen(more[row], window);
                    Assert.Equal(lastComputerAt.Left, at.Left, precision: 3);
                    Assert.Equal(lastComputerAt.Width, at.Width, precision: 3);

                    if (row > 0)
                        Assert.Equal(HardwareListPageTests.OnScreen(more[row - 1], window).Bottom, at.Top, precision: 3);
                }

                Assert.Equal(
                    [["Settings", "›"], ["Send feedback", "›"], ["About", "›"]],
                    more.Select(row => row.GetVisualDescendants().OfType<TextBlock>().Select(text => text.Text).ToArray()));
                Assert.Equal([new Thickness(0, 0, 0, 1), new Thickness(0, 0, 0, 1), new Thickness(0)], more.Select(row => row.BorderThickness));

                // Each with its own icon before its title, lines in the muted text's colour (owner's
                // choice, 2026-12-18) - the titles in one column, level with their icons.
                Assert.True(page.TryFindResource("Text_Muted_Fg", page.ActualThemeVariant, out object? muted));

                foreach ((Button row, string key) in more.Zip(["SettingsIcon", "FeedbackIcon", "AboutIcon"]))
                {
                    Avalonia.Controls.Shapes.Path drawing = row.GetVisualDescendants().OfType<Avalonia.Controls.Shapes.Path>().Single();
                    Assert.True(page.TryFindResource(key, out object? lines));
                    Assert.Same(lines, drawing.Data);
                    Assert.Same(muted, drawing.Stroke);

                    Rect drawingAt = HardwareListPageTests.OnScreen(drawing, window);
                    Rect titleAt = HardwareListPageTests.OnScreen(row.GetVisualDescendants().OfType<TextBlock>().First(), window);
                    Assert.Equal(lastComputerAt.Left + 16, drawingAt.Left, precision: 3);
                    Assert.Equal(24, drawingAt.Width, precision: 3);
                    Assert.Equal(drawingAt.Right + 14, titleAt.Left, precision: 3);
                    Assert.InRange(titleAt.Center.Y - drawingAt.Center.Y, -1, 1);
                }

                // Each opens what it names, from a tap out at its right end too.
                var touch = new Touch(window);

                foreach ((Button row, Type opens) in more.Zip([typeof(SettingsPage), typeof(FeedbackPage), typeof(AboutPage)]))
                {
                    HardwareListPageTests.ScrollTo(row);
                    var rightEnd = new Point(row.Bounds.Width - 4, row.Bounds.Height / 2);
                    touch.Release(row, touch.Press(row, rightEnd), rightEnd);
                    UiTest.WaitFor(() => main.CurrentPage?.GetType() == opens);
                    _ = main.PopAsync();
                    UiTest.WaitFor(() => main.CurrentPage == page);
                }
            }
            finally
            {
                WindowControls.Width = null;
                window.Close();
            }
        });
    }

    // An iPhone turned sideways keeps the page inside its safe area (62 pt at each side on an
    // iPhone 17 Pro Max), and the card and the list under it share one column inside it - the card
    // once worked its column out from the page's whole width, and stopped 62 pt short of the list
    // at each side.
    [Theory]
    [InlineData(956, 62, 0)]
    [InlineData(1200, 62, 66)]
    public void The_title_card_and_the_list_share_one_column_inside_the_safe_area(double width, double safeSide, double controls)
    {
        UiTest.Run(() =>
        {
            WindowControls.Width = () => controls;
            (Window window, MainView main) = this.Start(this.server.ClientCachingIn(this.cache.Path), width);

            try
            {
                var page = Assert.IsType<HardwareListPage>(main.CurrentPage);
                var list = (HardwareListViewModel)page.DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                page.SafeAreaPadding = new Thickness(safeSide, 0, safeSide, 20);
                window.UpdateLayout();

                Rect cardAt = HardwareListPageTests.OnScreen(page.FindControl<Border>("TitleCard")!, window);
                Rect lastComputerAt = HardwareListPageTests.OnScreen(HardwareListPageTests.Rows(page)[^1], window);
                double columnLeft = safeSide + Math.Max(16, (width - 2 * safeSide - WideScreen.ColumnWidth) / 2);

                Assert.Equal(columnLeft, lastComputerAt.Left, precision: 3);
                Assert.Equal(Math.Max(columnLeft, safeSide + 16 + controls), cardAt.Left, precision: 3);
                Assert.Equal(lastComputerAt.Right, cardAt.Right, precision: 3);
            }
            finally
            {
                WindowControls.Width = null;
                window.Close();
            }
        });
    }

    // Started with nothing on the phone: "Loading..." until the list comes, then each hardware -
    // its name and how many boards - and a tap anywhere across its row opens its boards: on its
    // summary, or out at the row's right end, as an iPhone's list rows are. The bar is there on the
    // boards' page and gone again back on the first.
    [Fact]
    public void Loading_until_the_list_comes_then_a_tap_anywhere_across_a_row_opens_its_boards()
    {
        UiTest.Run(() =>
        {
            this.server.Gate = new TaskCompletionSource();
            (Window window, MainView main) = this.Start(this.server.ClientCachingIn(this.cache.Path));

            try
            {
                var page = Assert.IsType<HardwareListPage>(main.CurrentPage);
                var list = (HardwareListViewModel)page.DataContext!;
                TextBlock loading = page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "Loading...");
                Assert.True(loading.IsEffectivelyVisible);
                Assert.Empty(HardwareListPageTests.Rows(page));
                TextBlock heading = page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "Computers");
                Assert.False(heading.IsEffectivelyVisible);
                Assert.False(page.FindControl<TextBlock>("Counts")!.IsEffectivelyVisible);
                Assert.True(page.FindControl<Button>("SettingsRow")!.IsEffectivelyVisible);

                this.server.Gate.SetResult();
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                window.UpdateLayout();

                Assert.False(loading.IsEffectivelyVisible);
                Assert.True(heading.IsEffectivelyVisible);
                List<Button> rows = HardwareListPageTests.Rows(page);
                Assert.Equal(
                    ["Commodore 64 | 2 boards | ›", "ZX Spectrum 16K/48K | 1 board | ›"],
                    rows.Select(row => string.Join(" | ", row.GetVisualDescendants().OfType<TextBlock>().Select(block => block.Text))));
                Assert.All(rows, row => Assert.Equal(window.Bounds.Width - 32, row.Bounds.Width, tolerance: 0.5));
                Assert.Equal([new Thickness(0, 0, 0, 1), new Thickness(0)], rows.Select(row => row.BorderThickness));

                var touch = new Touch(window);
                var end = new Point(rows[0].Bounds.Width - 4, rows[0].Bounds.Height / 2);
                touch.Release(rows[0], touch.Press(rows[0], end), end);
                UiTest.WaitFor(() => main.CurrentPage is BoardListPage);
                Assert.Equal("Commodore 64", ((PageViewModel)main.CurrentPage!.DataContext!).Title);
                window.UpdateLayout();
                Assert.True(HardwareListPageTests.Bar(main).IsEffectivelyVisible);

                _ = main.PopAsync();
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                Assert.False(HardwareListPageTests.Bar(main).IsEffectivelyVisible);

                TextBlock summary = rows[1].GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "1 board");
                touch.Tap(summary);
                UiTest.WaitFor(() => main.CurrentPage is BoardListPage);
                Assert.Equal("ZX Spectrum 16K/48K", ((PageViewModel)main.CurrentPage!.DataContext!).Title);
            }
            finally
            {
                this.server.Gate?.TrySetResult();
                window.Close();
            }
        });
    }

    // On mobile data with "Download over Wi-Fi only" (owner request, 2026-12-13): the
    // list saved on the phone, the server not asked, under a notice saying why - in the desktop's
    // notice colours, the rows in its table's, in either theme.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public async Task On_mobile_data_the_saved_list_shows_under_its_notice_without_asking_the_server(string theme)
    {
        var online = new HardwareListViewModel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), new FeedbackServer().Sender(), UsageServer.Off(new PhoneSettings()));
        await online.LoadCommand.ExecuteAsync(null);
        Assert.Equal(2, online.Hardware.Count);
        int asked;

        lock (this.server.Requests)
            asked = this.server.Requests.Count;

        UiTest.Run(() =>
        {
            var data = new DataClient(new HttpClient(this.server), FakeServer.Root, this.cache.Path) { UpdatesWait = () => true };
            (Window window, MainView main) = this.Start(data);
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                var page = Assert.IsType<HardwareListPage>(main.CurrentPage);
                var list = (HardwareListViewModel)page.DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                window.UpdateLayout();

                lock (this.server.Requests)
                    Assert.Equal(asked, this.server.Requests.Count);

                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(variant, key));

                TextBlock said = page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == PageViewModel.UpdatesWaitForWifiNotice);
                Border notice = said.FindAncestorOfType<Border>()!;
                Assert.True(notice.IsEffectivelyVisible);
                Assert.Equal(Resource("Notice_Bg"), notice.Background);
                Assert.Equal(Resource("Notice_Border"), notice.BorderBrush);
                Assert.Equal(Resource("Notice_Fg"), said.Foreground);

                Button first = HardwareListPageTests.Rows(page)[0];
                double noticeEnds = notice.TranslatePoint(new Point(0, notice.Bounds.Height), window)!.Value.Y;
                Assert.True(first.TranslatePoint(default, window)!.Value.Y >= noticeEnds - 0.5, "The first hardware is under the notice.");

                Assert.Equal(Resource("Table_BorderRowLine"), first.BorderBrush);
                Assert.Equal(Resource("Fg"), first.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "Commodore 64").Foreground);
                Assert.Equal(Resource("Text_Muted_Fg"), first.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "2 boards").Foreground);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The title card stays at the top (owner request, 2026-12-15: "the logo/icon will stay in top
    // and when looking for refreshed data, that shows below it"): pulled down, the list moves under
    // it, and the pull's spinner, in the gap above the list, is under it too.
    [Fact]
    public void Pulled_down_the_list_moves_under_the_title_card_which_stays()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(this.server.ClientCachingIn(this.cache.Path));

            try
            {
                var page = Assert.IsType<HardwareListPage>(main.CurrentPage);
                var list = (HardwareListViewModel)page.DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2 && !list.IsLoading);
                window.UpdateLayout();

                Border card = page.FindControl<Border>("TitleCard")!;
                Button first = HardwareListPageTests.Rows(page)[0];
                Rect cardBefore = HardwareListPageTests.OnScreen(card, window);
                Rect firstBefore = HardwareListPageTests.OnScreen(first, window);
                Assert.True(HardwareListPageTests.OnScreen(page.FindControl<Control>("Pull")!, window).Top >= cardBefore.Bottom, "The pull's gap is not under the card.");

                ScrollViewer scroller = page.GetVisualDescendants().OfType<ScrollViewer>().First();
                var touch = new Touch(window);
                var from = new Point(scroller.Bounds.Width / 2, 20);
                var finger = touch.Press(scroller, from);

                for (int step = 1; step <= 30; step++)
                    touch.Move(scroller, finger, from + new Vector(0, 2 * step));

                Assert.Equal(cardBefore, HardwareListPageTests.OnScreen(card, window));
                Assert.True(HardwareListPageTests.OnScreen(first, window).Top > firstBefore.Top + 20, "The list did not move down under the card.");

                touch.Release(scroller, finger, from + new Vector(0, 60));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Where a visual is drawn in the window, at the size drawn - smaller inside a Viewbox.
    private static Rect OnScreen(Visual visual, Visual window)
    {
        Matrix transform = visual.TransformToVisual(window)!.Value;
        return new Rect(visual.Bounds.Size).TransformToAABB(transform);
    }

    private static Border Bar(MainView main) =>
        main.GetVisualDescendants().OfType<Border>().Single(border => border.Name == "PART_NavigationBar");

    // Scrolled to, as a finger would before tapping a row lower than the window shows.
    private static void ScrollTo(Control row)
    {
        row.BringIntoView();
        Dispatcher.UIThread.RunJobs();
    }

    private static List<Button> Rows(HardwareListPage page) =>
        page.GetVisualDescendants().OfType<Button>().Where(button => button.DataContext is HardwareItem).ToList();

    // The app as it starts, in a phone-sized window, without the pages' slide.
    private (Window Window, MainView Main) Start(DataClient data, double width = 400)
    {
        var settings = new PhoneSettings();
        var main = new MainView(data, settings, new FeedbackServer().Sender(), UsageServer.Off(settings)) { PageTransition = null, ModalTransition = null };
        var window = new Window { Width = width, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        window.UpdateLayout();
        return (window, main);
    }
}
