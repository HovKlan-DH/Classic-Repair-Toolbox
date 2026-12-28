using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Presenters;
using Avalonia.Headless;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

public sealed class ComponentPanelViewTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // The line at the top saying how many pins have a baseline takes the panel down to the pins.
    [Fact]
    public void Tapping_the_baselines_line_scrolls_the_pins_to_the_top()
    {
        UiTest.Run(() =>
        {
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            var view = new ComponentPanelView { DataContext = panel };
            var window = new Window { Width = 400, Height = 300, Content = view };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                ScrollViewer scroller = view.FindControl<ScrollViewer>("Scroller")!;
                StackPanel pins = view.FindControl<StackPanel>("PinsSection")!;
                Button link = view.FindControl<Button>("BaselinesLink")!;
                Assert.True(link.IsVisible);

                // The strip comes first, so the link is scrolled to first, as a finger would.
                link.BringIntoView();
                Dispatcher.UIThread.RunJobs();
                double before = scroller.Offset.Y;
                double linkBottom = link.TranslatePoint(new Point(0, link.Bounds.Height), window)!.Value.Y;
                Assert.True(linkBottom <= window.Height, $"the link ends at {linkBottom}, below the window's {window.Height}");

                new Touch(window).Tap(link);

                Assert.True(scroller.Offset.Y > before);
                Assert.Equal(0, pins.TranslatePoint(default, scroller)!.Value.Y, tolerance: 1);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The strip of pictures and baselines, then right under it the box with the baselines line
    // and the region buttons (owner request, 2026-12-11: "directly below the new Pictures and
    // oscilloscope baselines"), then the files.
    [Fact]
    public void The_baselines_and_regions_box_comes_right_under_the_strip_and_before_the_files()
    {
        UiTest.Run(() =>
        {
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            var view = new ComponentPanelView { DataContext = panel };
            var window = new Window { Width = 400, Height = 2000, Content = view };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                ScrollViewer strip = view.FindControl<ScrollViewer>("Strip")!;
                Button link = view.FindControl<Button>("BaselinesLink")!;
                TextBlock files = view.GetVisualDescendants().OfType<TextBlock>().Single(t => t.Text == "Component local files");

                double stripBottom = strip.TranslatePoint(new Point(0, strip.Bounds.Height), view)!.Value.Y;
                double linkTop = link.TranslatePoint(default, view)!.Value.Y;
                double filesTop = files.TranslatePoint(default, view)!.Value.Y;

                Assert.InRange(linkTop - stripBottom, 0, 24);
                Assert.True(filesTop > linkTop, $"The files start at {filesTop}, the baselines box at {linkTop}.");
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pin's "Baseline" sits under its reading, starting where the reading starts (owner
    // request, 2026-12-11: "it looks wrong that the badge and the text for Expected reading is not
    // aligned").
    [Fact]
    public void A_pins_baseline_mark_lines_up_under_its_reading()
    {
        UiTest.Run(() =>
        {
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            var view = new ComponentPanelView { DataContext = panel };
            var window = new Window { Width = 400, Height = 2000, Content = view };
            window.Show();
            Dispatcher.UIThread.RunJobs();

            try
            {
                List<TextBlock> marks = view.GetVisualDescendants().OfType<TextBlock>()
                    .Where(t => t.Classes.Contains("baselineMark") && t.IsEffectivelyVisible).ToList();
                Assert.Equal(2, marks.Count);

                foreach (TextBlock mark in marks)
                {
                    TextBlock reading = mark.GetVisualParent()!.GetVisualChildren().OfType<TextBlock>().First();
                    Point readingAt = reading.TranslatePoint(default, view)!.Value;
                    Point markAt = mark.TranslatePoint(default, view)!.Value;

                    Assert.Equal(readingAt.X, markAt.X, tolerance: 0.5);
                    Assert.True(markAt.Y >= readingAt.Y + reading.Bounds.Height - 0.5, $"The mark is at {markAt.Y}, the reading ends at {readingAt.Y + reading.Bounds.Height}.");
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The strip is a row swiped sideways, on the schematic page, where the navigation's
    // swipe-back also watches every finger that moves sideways: the strip must keep the finger.
    // A finger moving up on it scrolls the panel instead.
    [Fact]
    public void The_strip_scrolls_sideways_under_a_finger_and_the_panel_up_and_down()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();

            for (int pin = 100; pin < 110; pin++)
                board.ScopeBaselines.Add(new ComponentImageRow { BoardLabel = "U7", Region = "PAL", Pin = $"{pin}", Name = "More", File = "Scope baseline/U7_2_PAL.png" });

            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            model.Select("U7");
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                ScrollViewer strip = page.GetVisualDescendants().OfType<ScrollViewer>().Single(s => s.Name == "Strip");
                ScrollViewer scroller = page.GetVisualDescendants().OfType<ScrollViewer>().Single(s => s.Name == "Scroller");
                Assert.True(strip.Extent.Width > strip.Viewport.Width + 200, $"The strip is {strip.Extent.Width} wide in {strip.Viewport.Width}.");

                var touch = new Touch(window);
                var start = new Point(300, 40);
                var finger = touch.Press(strip, start);

                // Held still a moment before it lifts, both times: lifted while moving, the strip glided
                // on as the moves' timing had it - on a slow machine back to its start (2026-12-28).
                for (int step = 1; step <= 60; step++)
                    touch.Move(strip, finger, start - new Vector(2 * step, 0));

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(strip, finger, start - new Vector(120, 0));
                Assert.True(strip.Offset.X > 60, $"The strip moved {strip.Offset.X} under a finger moved 120 sideways.");

                finger = touch.Press(strip, start);

                for (int step = 1; step <= 40; step++)
                    touch.Move(strip, finger, start - new Vector(0, 2 * step));

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(strip, finger, start - new Vector(0, 80));
                Assert.True(scroller.Offset.Y > 30, $"The panel scrolled {scroller.Offset.Y} under a finger moved 80 up.");
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // What the strip shows, and a screen more: on a 375-point phone, the first 7 tiles at first.
    [Fact]
    public void The_thumbnails_wanted_are_those_on_screen_and_a_screen_more()
    {
        Assert.Equal(7, ComponentPanelView.ThumbnailsFor(0, 375));
        Assert.Equal(17, ComponentPanelView.ThumbnailsFor(10 * ComponentPanelView.TileStride, 375));
    }

    // Each of the panel's rows, tapped, opens what it names: a tile of the strip its picture, at
    // it; a pin's row its baseline - and a pin without one takes no tap; a file, said to be
    // downloading until it opens under its name; a link, in the phone's browser.
    [Fact]
    public void Each_row_tapped_opens_what_it_names_and_a_pin_without_a_baseline_takes_no_tap()
    {
        UiTest.Run(() =>
        {
            var navigator = new RecordingNavigator();
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), navigator, new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 2000);

            try
            {
                var touch = new Touch(window);

                touch.Tap(ComponentPanelViewTests.RowOf<PictureItem>(view, item => item.Name == "Pin 2 - A0"));
                ImageViewerViewModel viewer = Assert.IsType<ImageViewerViewModel>(Assert.Single(navigator.Pages));
                Assert.Equal("U7 | CPU | 6510", viewer.Title);
                Assert.Equal("2 of 3", viewer.Counter);

                touch.Tap(ComponentPanelViewTests.RowOf<PinItem>(view, pin => pin.Pin == "40"));
                Assert.Equal("Pin 40 - RES", Assert.IsType<ImageViewerViewModel>(navigator.Pages[^1]).Heading);

                touch.Tap(ComponentPanelViewTests.RowOf<PinItem>(view, pin => pin.Pin == "1"));
                Assert.Equal(2, navigator.Pages.Count);

                this.server.FilesGate = new TaskCompletionSource();
                Button datasheet = ComponentPanelViewTests.RowOf<FileItem>(view, file => file.Name == "6510 datasheet");
                touch.Tap(datasheet);
                Assert.True(ComponentPanelViewTests.Text(datasheet, "Downloading...").IsEffectivelyVisible);
                Assert.False(ComponentPanelViewTests.Text(datasheet, "PDF").IsEffectivelyVisible);

                this.server.FilesGate.SetResult();
                UiTest.WaitFor(() => navigator.Files.Count == 1);
                Assert.Equal("6510 datasheet", navigator.Files[0].Title);
                Assert.True(File.Exists(navigator.Files[0].Path));
                Assert.True(ComponentPanelViewTests.Text(datasheet, "PDF").IsEffectivelyVisible);
                Assert.False(ComponentPanelViewTests.Text(datasheet, "Downloading...").IsEffectivelyVisible);

                touch.Tap(ComponentPanelViewTests.RowOf<LinkItem>(view, link => link.Name == "6510 on Wikipedia"));
                Assert.Equal(new Uri("https://en.wikipedia.org/wiki/MOS_Technology_6510"), Assert.Single(navigator.Links));
            }
            finally
            {
                this.server.FilesGate?.TrySetResult();
                window.Close();
            }
        });
    }

    // A file that cannot be had says why under its name, in the failure colour, and a tap tries
    // it again.
    [Fact]
    public void A_file_that_cannot_be_had_says_why_and_a_tap_tries_it_again()
    {
        UiTest.Run(() =>
        {
            var navigator = new RecordingNavigator();
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), navigator, new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 2000);

            try
            {
                var touch = new Touch(window);
                Button datasheet = ComponentPanelViewTests.RowOf<FileItem>(view, file => file.Name == "6510 datasheet");
                var item = (FileItem)datasheet.DataContext!;

                this.server.Offline = true;
                touch.Tap(datasheet);
                UiTest.WaitFor(() => !item.IsOpening);
                window.UpdateLayout();

                TextBlock problem = datasheet.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == item.Problem);
                Assert.True(problem.IsEffectivelyVisible);
                Assert.Equal(window.FindResource(window.ActualThemeVariant, "Text_Fail_Fg"), problem.Foreground);
                Assert.Empty(navigator.Files);

                this.server.Offline = false;
                touch.Tap(datasheet);
                UiTest.WaitFor(() => navigator.Files.Count == 1);
                window.UpdateLayout();
                Assert.Null(item.Problem);
                Assert.False(problem.IsEffectivelyVisible);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The regions as the desktop's region buttons: the chosen one filled with its colours. Another
    // tapped is chosen and remembered for the board, and the strip shows its baselines; the
    // chosen one tapped again changes nothing.
    [Fact]
    public void A_region_tapped_is_chosen_in_its_colours_with_its_baselines_and_tapped_again_changes_nothing()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), settings, Fixtures.Board(), Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 2000);

            try
            {
                Button pal = ComponentPanelViewTests.RowOf<Choice>(view, choice => choice.Name == "PAL");
                Button ntsc = ComponentPanelViewTests.RowOf<Choice>(view, choice => choice.Name == "NTSC");

                void Chosen(Button chosen, Button other)
                {
                    var choice = (Choice)chosen.DataContext!;
                    Assert.Same(choice.Fill, chosen.Background);
                    Assert.Same(choice.Ink, chosen.Foreground);
                    Assert.NotSame(((Choice)other.DataContext!).Fill, other.Background);
                }

                Chosen(pal, ntsc);
                Assert.Equal(["Pinout", "Pin 2 - A0", "Pin 40 - RES"], ComponentPanelViewTests.Tiles(view));

                var touch = new Touch(window);
                touch.Tap(ntsc);
                window.UpdateLayout();

                Chosen(ntsc, pal);
                Assert.Equal(["Pinout", "Pin 2 - A0"], ComponentPanelViewTests.Tiles(view));
                Assert.Equal("NTSC", settings.RegionFor(Fixtures.BoardId));

                IReadOnlyList<PictureItem> shown = panel.Gallery;
                touch.Tap(ntsc);
                Assert.Same(shown, panel.Gallery);
                Chosen(ntsc, pal);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A chip can have 64 baselines (about 3 MB): the strip's thumbnails load as it is scrolled
    // near them - those on screen and a screen more - not all at once.
    [Fact]
    public void The_strips_thumbnails_load_as_a_finger_scrolls_it_near_them()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();

            for (int pin = 100; pin < 140; pin++)
                board.ScopeBaselines.Add(new ComponentImageRow { BoardLabel = "U7", Region = "PAL", Pin = $"{pin}", Name = "More", File = "Scope baseline/U7_2_PAL.png" });

            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 800);

            try
            {
                ScrollViewer strip = view.FindControl<ScrollViewer>("Strip")!;
                int Loaded() => panel.Gallery.Count(picture => picture.Thumbnail is not null);
                int Wanted() => ComponentPanelView.ThumbnailsFor(strip.Offset.X, strip.Viewport.Width);
                Assert.Equal(43, panel.Gallery.Count);

                UiTest.WaitFor(() => Loaded() == Wanted());
                ComponentPanelViewTests.Settle();
                Assert.Equal(7, Loaded());

                var touch = new Touch(window);
                var start = new Point(300, 40);
                var finger = touch.Press(strip, start);

                for (int step = 1; step <= 150; step++)
                    touch.Move(strip, finger, start - new Vector(2 * step, 0));

                // Held still a moment before it lifts, so the strip does not glide on. Lifted while
                // moving, it glided as far as the moves' timing made it - under a busy machine to
                // its end, where every thumbnail is wanted.
                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(strip, finger, start - new Vector(300, 0));
                UiTest.WaitFor(() => Loaded() == Wanted());
                ComponentPanelViewTests.Settle();

                Assert.True(strip.Offset.X is >= 250 and <= 300, $"The strip scrolled {strip.Offset.X} under a finger drawn 300 along it.");
                Assert.True(Wanted() > 7, $"The strip scrolled to {strip.Offset.X} wants no more than at first.");
                Assert.Equal(Wanted(), Loaded());
                Assert.True(Loaded() < panel.Gallery.Count, $"All {Loaded()} thumbnails loaded, the strip at {strip.Offset.X}.");
                Assert.All(panel.Gallery.Take(Loaded()), picture => Assert.NotNull(picture.Thumbnail));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Another component - or the same, chosen again - opens its panel at its title and its strip
    // at its first picture, not where the last panel was scrolled to.
    [Fact]
    public void Another_component_opens_at_its_title_and_its_strip_at_its_first_picture()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();

            for (int pin = 100; pin < 120; pin++)
                board.ScopeBaselines.Add(new ComponentImageRow { BoardLabel = "U7", Region = "PAL", Pin = $"{pin}", Name = "More", File = "Scope baseline/U7_2_PAL.png" });

            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            using var first = new ComponentPanel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, "U7");
            using var again = new ComponentPanel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(first, 300);

            try
            {
                ScrollViewer scroller = view.FindControl<ScrollViewer>("Scroller")!;
                ScrollViewer strip = view.FindControl<ScrollViewer>("Strip")!;
                strip.Offset = new Vector(500, 0);
                scroller.Offset = new Vector(0, 200);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                Assert.Equal(new Vector(500, 0), strip.Offset);
                Assert.Equal(new Vector(0, 200), scroller.Offset);

                view.DataContext = again;
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.Equal(default, strip.Offset);
                Assert.Equal(default, scroller.Offset);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pin without a baseline takes no tap - but a finger drawn up its row scrolls the panel, as
    // on any other row.
    [Fact]
    public void A_finger_drawn_up_a_pin_without_a_baseline_scrolls_the_panel()
    {
        UiTest.Run(() =>
        {
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 300);

            try
            {
                ScrollViewer scroller = view.FindControl<ScrollViewer>("Scroller")!;
                Button row = ComponentPanelViewTests.RowOf<PinItem>(view, pin => pin.Pin == "1");
                Assert.False(((PinItem)row.DataContext!).HasImage);
                scroller.Offset = new Vector(0, row.TranslatePoint(default, (Visual)scroller.Content!)!.Value.Y - 120);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                double before = scroller.Offset.Y;

                var touch = new Touch(window);
                var start = new Point(row.Bounds.Width / 2, row.Bounds.Height / 2);
                var finger = touch.Press(row, start);

                for (int step = 1; step <= 30; step++)
                    touch.Move(row, finger, start - new Vector(0, 2 * step));

                touch.Release(row, finger, start - new Vector(0, 60));
                Assert.True(scroller.Offset.Y > before + 20, $"The panel scrolled from {before} to {scroller.Offset.Y} under a finger drawn up 60.");
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A pin without a baseline opens nothing, so its row is disabled - and it looks like every
    // other pin's (owner decision, 2026-12-14): the theme's disabled look had dimmed its text to a
    // third and put it on a grey fill.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void A_pin_without_a_baseline_looks_like_the_other_pins_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            using var panel = new ComponentPanel(this.server.ClientCachingIn(this.cache.Path), new RecordingNavigator(), new PhoneSettings(), Fixtures.Board(), Fixtures.BoardTitle, "U7");
            (ComponentPanelView view, Window window) = ComponentPanelViewTests.Show(panel, 2000);
            window.RequestedThemeVariant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            Dispatcher.UIThread.RunJobs();
            window.UpdateLayout();

            try
            {
                Button without = ComponentPanelViewTests.RowOf<PinItem>(view, pin => pin.Pin == "1");
                Button with = ComponentPanelViewTests.RowOf<PinItem>(view, pin => pin.Pin == "40");
                Assert.False(without.IsEffectivelyEnabled);
                Assert.True(with.IsEffectivelyEnabled);

                ContentPresenter plain = ComponentPanelViewTests.Presenter(with);
                ContentPresenter shown = ComponentPanelViewTests.Presenter(without);
                Assert.Equal(ComponentPanelViewTests.Colour(plain.Background), ComponentPanelViewTests.Colour(shown.Background));
                Assert.Equal(ComponentPanelViewTests.Colour(plain.Foreground), ComponentPanelViewTests.Colour(shown.Foreground));
                Assert.Equal(ComponentPanelViewTests.Colour(plain.BorderBrush), ComponentPanelViewTests.Colour(shown.BorderBrush));
                Assert.Equal(ComponentPanelViewTests.Colour(window.FindResource(window.ActualThemeVariant, "Fg") as IBrush), ComponentPanelViewTests.Colour(shown.Foreground));

                TextBlock name = without.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "VCC");
                TextBlock other = with.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "RES");
                Assert.Equal(ComponentPanelViewTests.Colour(other.Foreground), ComponentPanelViewTests.Colour(name.Foreground));
                Assert.Equal(with.Opacity, without.Opacity);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The panel alone, 400 points wide, as it is in the schematic page's sheet.
    private static (ComponentPanelView View, Window Window) Show(ComponentPanel panel, double height)
    {
        var view = new ComponentPanelView { DataContext = panel };
        var window = new Window { Width = 400, Height = height, Content = view };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return (view, window);
    }

    // The button of the row (or tile, or region) showing the item.
    private static Button RowOf<T>(ComponentPanelView view, Func<T, bool> which) =>
        view.GetVisualDescendants().OfType<Button>().Single(button => button.DataContext is T item && which(item) && button.IsEffectivelyVisible);

    private static ContentPresenter Presenter(Button row) =>
        row.GetVisualDescendants().OfType<ContentPresenter>().First(presenter => presenter.Name == "PART_ContentPresenter");

    // A brush's colour as drawn: its colour with its opacity, transparent for none.
    private static Color Colour(IBrush? brush) => brush switch
    {
        null => Colors.Transparent,
        ISolidColorBrush solid => Color.FromArgb((byte)Math.Round(solid.Color.A * solid.Opacity), solid.Color.R, solid.Color.G, solid.Color.B),
        _ => throw new InvalidOperationException($"Not a plain colour: {brush}"),
    };

    private static TextBlock Text(Control row, string text) =>
        row.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == text);

    private static List<string> Tiles(ComponentPanelView view) =>
        view.GetVisualDescendants().OfType<Button>().Select(button => button.DataContext).OfType<PictureItem>().Select(picture => picture.Name).ToList();

    // A moment for anything more to happen - thumbnails beyond those wanted must not load.
    private static void Settle()
    {
        for (int pass = 0; pass < 10; pass++)
        {
            Thread.Sleep(20);
            Dispatcher.UIThread.RunJobs();
        }
    }}
