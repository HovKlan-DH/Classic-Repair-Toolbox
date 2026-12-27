using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

public sealed class SchematicPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // The component panel's handle, dragged up a fifth of the page by a finger that strays
    // sideways as a finger does: the panel follows it, and the phone remembers the size - the
    // swipe-back must not take the finger on the way.
    [Fact]
    public void Dragging_the_panels_handle_resizes_it_and_the_size_is_remembered()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            model.Select("U7");
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                Grid layout = page.FindControl<Grid>("Layout")!;
                Grid handle = page.FindControl<Grid>("Handle")!;
                Border sheet = page.FindControl<Border>("Sheet")!;
                double pageHeight = layout.Bounds.Height;
                Assert.True(pageHeight > 400, $"The page was laid out {layout.Bounds.Size}.");
                // Within a point: layout rounds to whole pixels.
                Assert.Equal(0.4 * pageHeight, sheet.Bounds.Height, tolerance: 1);

                var touch = new Touch(window);
                var start = new Point(40, 20);
                var finger = touch.Press(handle, start);

                for (int step = 1; step <= 4; step++)
                    touch.Move(handle, finger, start + new Vector(10 * step, -0.05 * pageHeight * step));

                touch.Release(handle, finger, start + new Vector(40, -0.2 * pageHeight));
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(0.6, settings.SheetShare, precision: 3);
                Assert.Equal(0.6 * pageHeight, sheet.Bounds.Height, tolerance: 1);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // *** A DRAG THE SYSTEM TOOK THE FINGER FROM WAS NOT REMEMBERED (2026-12-11). *** Notification
    // Center pulled down mid-drag: the panel stayed where it was dragged, but the next schematic
    // opened it at the old size.
    [Fact]
    public void A_drag_that_loses_the_finger_keeps_the_size_it_reached()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            model.Select("U7");
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                Grid handle = page.FindControl<Grid>("Handle")!;
                double pageHeight = page.FindControl<Grid>("Layout")!.Bounds.Height;
                IPointer? pointer = null;
                handle.AddHandler(InputElement.PointerPressedEvent, (_, e) => pointer = e.Pointer, RoutingStrategies.Bubble, handledEventsToo: true);

                var touch = new Touch(window);
                var start = new Point(40, 20);
                var finger = touch.Press(handle, start);
                int steps = (int)Math.Ceiling(0.2 * pageHeight / 2);

                for (int step = 1; step <= steps; step++)
                    touch.Move(handle, finger, start + new Vector(0, -0.2 * pageHeight * step / steps));

                pointer!.Capture(null);
                Dispatcher.UIThread.RunJobs();

                Assert.Equal(0.6, settings.SheetShare, precision: 3);
                touch.Release(handle, finger, start);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // "A button in top-right corner showing "Clear", that will deselect the component again"
    // (owner request, 2026-12-11) - in the page's top bar, outside the page, so tapped there.
    [Fact]
    public void Clear_in_the_top_bar_shows_while_a_component_is_chosen_and_lets_it_go()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                Button clear = page.FindControl<Button>("ClearButton")!;
                Assert.False(clear.IsEffectivelyVisible);

                model.Select("U7");
                Dispatcher.UIThread.RunJobs();
                Assert.True(clear.IsEffectivelyVisible);

                new Touch(window).Tap(clear);

                Assert.Null(model.Selected);
                Assert.False(clear.IsEffectivelyVisible);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // Turned sideways, the schematic has the whole screen (owner request, 2026-12-13): the
    // navigation bar and the component panel go, what is over the picture stays, and turned
    // upright again both come back - the panel at its size, the component still chosen.
    [Fact]
    public void Turned_sideways_the_schematic_has_the_whole_screen_and_upright_the_bars_come_back()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            model.Select("U7");
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                Border sheet = page.FindControl<Border>("Sheet")!;
                Button clear = page.FindControl<Button>("ClearButton")!;
                Grid layout = page.FindControl<Grid>("Layout")!;
                Assert.True(sheet.IsEffectivelyVisible);
                Assert.True(clear.IsEffectivelyVisible);
                double sheetUpright = sheet.Bounds.Height;

                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.False(NavigationPage.GetHasNavigationBar(page));
                Assert.False(sheet.IsEffectivelyVisible);
                Assert.False(clear.IsEffectivelyVisible);
                Assert.Equal(window.Bounds.Height, layout.Bounds.Height, tolerance: 1);
                Assert.Equal("U7", model.Selected?.Label);

                // Edge to edge, filling the width; what is over the picture inside the safe area
                // (an iPhone 17 Pro Max's, sideways), and short of "Keep screen on" in the top
                // right corner (44 points, 8 between).
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Assert.False(page.AutomaticallyApplySafeAreaPadding);
                Assert.True(picture.FillsWidth);
                page.SafeAreaPadding = new Thickness(62, 0, 62, 20);
                Assert.Equal(new Thickness(70, 8, 70 + 44 + 8, 8), page.FindControl<StackPanel>("OverPicture")!.Margin);
                Assert.Equal(new Thickness(62, 0, 62, 0), page.FindControl<StatusPanel>("Status")!.Margin);

                // Upright, as iOS then says: no safe area here (the headless window's).
                page.SafeAreaPadding = default;
                (window.Width, window.Height) = (400, 800);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.True(NavigationPage.GetHasNavigationBar(page));
                Assert.True(sheet.IsEffectivelyVisible);
                Assert.True(clear.IsEffectivelyVisible);
                Assert.Equal(sheetUpright, sheet.Bounds.Height, tolerance: 1);
                Assert.True(page.AutomaticallyApplySafeAreaPadding);
                Assert.False(picture.FillsWidth);
                Assert.Equal(new Thickness(8), page.FindControl<StackPanel>("OverPicture")!.Margin);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // In a window a little taller than wide - an iPad's, the desktop preview's - the page is
    // upright and stays so: its own size, wider than high under the bar and higher than wide
    // without it, turned it sideways and upright again on every layout.
    [Fact]
    public void A_window_a_little_taller_than_wide_keeps_the_page_upright()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                (window.Width, window.Height) = (800, 830);

                for (int pass = 0; pass < 6; pass++)
                {
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();
                    Assert.True(NavigationPage.GetHasNavigationBar(page), $"Sideways after {pass + 1} layouts.");
                    Assert.True(page.Bounds.Width > page.Bounds.Height, "The page under its bar is wider than high, as the test means.");
                }
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    [Fact]
    public void Sideways_in_an_iPads_window_what_is_over_the_picture_keeps_clear_of_its_window_controls()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            DataClient data = this.server.ClientCachingIn(this.cache.Path);
            var model = new SchematicViewModel(data, new RecordingNavigator(), new PhoneSettings(), board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
            model.Select("U7");
            WindowControls.Width = () => 66;
            var page = new SchematicPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                // Upright the page keeps inside its bar's row, which MainView moves past them.
                Assert.Equal(new Thickness(8), page.FindControl<StackPanel>("OverPicture")!.Margin);

                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                page.SafeAreaPadding = new Thickness(0, 24, 0, 20);

                Assert.False(page.AutomaticallyApplySafeAreaPadding);
                Assert.Equal(new Thickness(8 + 66, 8 + 24, 8 + 44 + 8, 8), page.FindControl<StackPanel>("OverPicture")!.Margin);
                Assert.Equal(new Thickness(66, 0, 0, 0), page.FindControl<StatusPanel>("Status")!.Margin);
            }
            finally
            {
                WindowControls.Width = null;
                window.Close();
                model.Dispose();
            }
        });
    }

    // A tap on a component on the schematic chooses it: its panel opens under the picture, its
    // rectangles are drawn, and "Clear" comes to the top bar. A tap on another chooses that one;
    // one on any of the chosen component's rectangles again, or beside every component, lets it
    // go (owner request, 2026-12-11), and the hint is back.
    [Fact]
    public void A_tap_on_a_component_chooses_it_and_one_on_it_again_or_beside_every_component_lets_it_go()
    {
        UiTest.Run(() =>
        {
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(new PhoneSettings());

            try
            {
                ZoomImage picture = SchematicPageTests.PictureOfItsSize(page);
                Border sheet = page.FindControl<Border>("Sheet")!;
                Button clear = page.FindControl<Button>("ClearButton")!;
                TextBlock hint = page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == model.Hint);
                var touch = new Touch(window);

                void TapAt(double x, double y)
                {
                    window.UpdateLayout();
                    Point at = picture.OnScreen(new Point(x, y));
                    Assert.True(new Rect(picture.Bounds.Size).Contains(at), $"({x}, {y}) of the picture is at {at}, off the screen.");
                    touch.Release(picture, touch.Press(picture, at), at);
                }

                void Chosen(string? label)
                {
                    window.UpdateLayout();
                    Assert.Equal(label, model.Selected?.Label);
                    Assert.Equal(label is null, hint.IsEffectivelyVisible);
                    Assert.Equal(label is not null, sheet.IsEffectivelyVisible);
                    Assert.Equal(label is not null, clear.IsEffectivelyVisible);
                    Assert.Equal(label is null ? 0 : label == "U7" ? 2 : 1, picture.Highlights?.Count ?? 0);
                }

                Chosen(null);

                // U7's large rectangle, U19's, then U7's small one.
                TapAt(250, 240);
                Chosen("U7");
                Assert.Equal("U7 | CPU | 6510", model.Selected!.Title);

                TapAt(600, 550);
                Chosen("U19");

                TapAt(920, 220);
                Chosen("U7");

                // U7's large rectangle again: let go.
                TapAt(250, 240);
                Chosen(null);

                // U19, then beside every component: let go.
                TapAt(600, 550);
                Chosen("U19");
                TapAt(50, 700);
                Chosen(null);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // The nets traced by a tap are named over the top of the picture, with a Clear that lets them
    // all go. The bar takes its own taps: one on its words, or on its Clear, does not reach the
    // picture under it - where it would have let the chosen component go.
    [Fact]
    public void The_traced_nets_bar_over_the_picture_lets_them_go_and_keeps_its_taps_from_the_picture()
    {
        UiTest.Run(() =>
        {
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(new PhoneSettings());

            try
            {
                ZoomImage picture = SchematicPageTests.PictureOfItsSize(page);
                Border bar = page.FindControl<Border>("TracedBar")!;
                Assert.False(bar.IsEffectivelyVisible);

                model.Select("U7");
                model.Trace("A0");
                model.Trace("~{RESET}");
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.True(bar.IsEffectivelyVisible);
                TextBlock words = bar.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Inlines?.Text?.StartsWith("Traced: ", StringComparison.Ordinal) == true);
                Assert.Equal("Traced: /RESET, A0", words.Inlines!.Text);
                Point top = bar.TranslatePoint(default, picture)!.Value;
                Assert.Equal(new Point(8, 8), top);
                Assert.True(bar.Bounds.Width <= picture.Bounds.Width - 16);

                var touch = new Touch(window);
                touch.Release(words, touch.Press(words, new Point(4, words.Bounds.Height / 2)), new Point(4, words.Bounds.Height / 2));
                Assert.Equal("U7", model.Selected?.Label);
                Assert.Equal("/RESET, A0", model.TracedText);

                touch.Tap(bar.GetVisualDescendants().OfType<Button>().Single());
                Assert.Null(model.TracedText);
                Assert.False(bar.IsEffectivelyVisible);
                Assert.Equal("U7", model.Selected?.Label);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // "Keep screen on" in a right corner of the picture (owner requests, 2026-12-15: "always
    // visible"): the bottom upright, and the top sideways, where the bar is gone - there inside
    // the safe area. Its note is on its left. Off on the page's own colours; a
    // tap turns it on, in the desktop's green, says so beside it, and does not reach the picture
    // under it, where it would have let the chosen component go.
    [Fact]
    public void Keep_screen_on_is_in_the_pictures_corner_upright_and_sideways_and_its_tap_stays_off_the_picture()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(settings);

            try
            {
                ZoomImage picture = SchematicPageTests.PictureOfItsSize(page);
                Button toggle = page.FindControl<Button>("KeepScreenOnButton")!;
                Border note = page.FindControl<Border>("ScreenNote")!;
                model.Select("U7");
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(page.ActualThemeVariant, key));
                Rect Where(Control control) => new(control.TranslatePoint(default, picture)!.Value, control.Bounds.Size);

                Assert.True(toggle.IsEffectivelyVisible);
                Assert.Equal(new Point(picture.Bounds.Width - 8, picture.Bounds.Height - 8), Where(toggle).BottomRight);
                Assert.Equal(Resource("Bg"), toggle.Background);
                Assert.Equal(Resource("Fg"), toggle.GetVisualDescendants().OfType<Avalonia.Controls.Shapes.Path>().Single().Stroke);
                Assert.False(note.IsVisible);
                Assert.Equal("Keep screen on: off", AutomationProperties.GetName(toggle));

                new Touch(window).Tap(toggle);

                Assert.True(settings.KeepScreenOn);
                Assert.Equal("Keep screen on: on", AutomationProperties.GetName(toggle));
                Assert.Equal(Resource("Button_Ok_Bg"), toggle.Background);
                Assert.Equal(Resource("Button_Ok_Fg"), toggle.GetVisualDescendants().OfType<Avalonia.Controls.Shapes.Path>().Single().Stroke);
                Assert.True(note.IsEffectivelyVisible);
                Assert.Equal("Screen stays on", note.GetVisualDescendants().OfType<TextBlock>().Single().Text);
                Assert.Equal(Resource("Schematics_TemporaryBar_Bg"), note.Background);
                Assert.Equal(Where(toggle).Left - 8, Where(note).Right);
                Assert.Equal("U7", model.Selected?.Label);

                // Sideways, with an iPhone 17 Pro Max's safe area: the top right corner (owner
                // request, 2026-12-15), clear of the screen's corner, the note on its left - and the
                // traced bar over the picture's top stopping short of it, its Clear not under it.
                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                page.SafeAreaPadding = new Thickness(62, 0, 62, 20);
                window.UpdateLayout();

                Assert.False(NavigationPage.GetHasNavigationBar(page));
                Assert.True(toggle.IsEffectivelyVisible);
                Assert.Equal(new Point(picture.Bounds.Width - 8 - 62, 8), Where(toggle).TopRight);
                Assert.Equal(Where(toggle).Left - 8, Where(note).Right);
                Assert.Equal(Where(toggle).Left - 8, Where(page.FindControl<StackPanel>("OverPicture")!).Right);

                // Upright again: back in the bottom right corner, the note on its left.
                page.SafeAreaPadding = default;
                (window.Width, window.Height) = (400, 800);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.Equal(new Point(picture.Bounds.Width - 8, picture.Bounds.Height - 8), Where(toggle).BottomRight);
                Assert.Equal(Where(toggle).Left - 8, Where(note).Right);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // A second finger on the handle mid-drag - a thumb holding the phone - neither takes the drag
    // over nor ends it: the first finger goes on dragging, and its size is the one remembered.
    [Fact]
    public void A_second_finger_on_the_handle_mid_drag_neither_takes_it_over_nor_ends_it()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(settings);
            model.Select("U7");
            Dispatcher.UIThread.RunJobs();
            window.UpdateLayout();

            try
            {
                Grid handle = page.FindControl<Grid>("Handle")!;
                Border sheet = page.FindControl<Border>("Sheet")!;
                double pageHeight = page.FindControl<Grid>("Layout")!.Bounds.Height;
                var touch = new Touch(window);
                var start = new Point(40, 20);
                var finger = touch.Press(handle, start);

                for (int step = 1; step <= 10; step++)
                    touch.Move(handle, finger, start - new Vector(0, 0.01 * pageHeight * step));

                Assert.Equal(0.5 * pageHeight, sheet.Height, precision: 3);

                var other = new Point(handle.Bounds.Width - 40, 20);
                var second = touch.Press(handle, other);

                for (int step = 1; step <= 3; step++)
                    touch.Move(handle, second, other - new Vector(2 * step, 2 * step));

                Assert.Equal(0.5 * pageHeight, sheet.Height, precision: 3);

                for (int step = 11; step <= 20; step++)
                    touch.Move(handle, finger, start - new Vector(0, 0.01 * pageHeight * step));

                touch.Release(handle, second, other - new Vector(6, 6));
                Assert.Equal(0.6 * pageHeight, sheet.Height, precision: 3);
                Assert.Equal(0.4, settings.SheetShare, precision: 3);

                touch.Release(handle, finger, start - new Vector(0, 0.2 * pageHeight));
                Assert.Equal(0.6, settings.SheetShare, precision: 3);
                Assert.Equal(0.6 * pageHeight, sheet.Height, precision: 3);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // The desktop's colours: the schematic on the page's background, as the desktop draws it, the
    // panel and its handle as its panels, and over the picture its notices' colours.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_colours_are_the_desktops_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(new PhoneSettings());
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;
            model.Select("U7");
            model.Trace("A0");
            Dispatcher.UIThread.RunJobs();

            try
            {
                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(variant, key));

                Border sheet = page.FindControl<Border>("Sheet")!;
                Border traced = page.FindControl<Border>("TracedBar")!;
                Assert.Equal(Resource("Bg"), page.FindControl<ZoomImage>("Picture")!.Background);
                Assert.Equal(Resource("Bg"), sheet.Background);
                Assert.Equal(Resource("Panel_Border"), sheet.BorderBrush);
                Assert.Equal(Resource("Panel_Border"), page.FindControl<Grid>("Handle")!.Children.OfType<Border>().Single().Background);
                Assert.Equal(Resource("Panel_Border"), page.FindControl<Panel>("Footer")!.Children.OfType<Border>().First().BorderBrush);
                Assert.Equal(Resource("AccentTextFillColorPrimaryBrush"), page.FindControl<Button>("ClearButton")!.Foreground);
                Assert.Equal(Resource("Schematics_TemporaryBar_Bg"), traced.Background);
                Assert.Equal(Resource("Schematics_TemporaryBar_Border"), traced.BorderBrush);
                Assert.Equal(Resource("Schematics_TemporaryBar_Fg"), traced.GetVisualDescendants().OfType<TextBlock>().First(block => block.Inlines?.Count > 0).Foreground);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // On an iPad turned sideways the schematic has the whole screen too, as on the phone (owner
    // request, 2026-12-16: "I still want to see only the schematic image, and not the component
    // info. In this mode it is more focused on the schematic image") - no bar, no hint, no panel,
    // the picture edge to edge and the left edge left to the swipe back, however high the window.
    // A tap on the picture still chooses; turned upright, its panel is there at its remembered size.
    [Fact]
    public void On_an_iPad_turned_sideways_the_schematic_has_the_whole_screen_too()
    {
        UiTest.Run(() =>
        {
            (SchematicViewModel model, SchematicPage page, Window window) = this.Open(new PhoneSettings());

            try
            {
                ZoomImage picture = SchematicPageTests.PictureOfItsSize(page);
                Grid layout = page.FindControl<Grid>("Layout")!;
                Panel footer = page.FindControl<Panel>("Footer")!;
                Border sheet = page.FindControl<Border>("Sheet")!;
                double sheetUpright = model.SheetShare;
                var touch = new Touch(window);

                void Resize(double width, double height)
                {
                    (window.Width, window.Height) = (width, height);
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();
                }

                void WholeScreen(string iPad)
                {
                    Assert.False(NavigationPage.GetHasNavigationBar(page), $"{iPad}: the bar is shown.");
                    Assert.False(footer.IsVisible, $"{iPad}: the hint or the panel is shown.");
                    Assert.False(page.AutomaticallyApplySafeAreaPadding, $"{iPad}: the picture is kept off the screen's edges.");
                    Assert.True(picture.FillsWidth, $"{iPad}: the picture does not fill the width.");
                    Assert.True(picture.LeavesEdgeToSwipeBack, $"{iPad}: the left edge is not left to the swipe back.");
                    Assert.Equal(new Size(window.Width, window.Height), picture.Bounds.Size);
                }

                // A 13" iPad sideways, nothing chosen yet: the picture alone.
                Resize(1376, 1032);
                WholeScreen("13-inch");

                // U7 tapped on the picture: chosen, and still only the picture.
                Point u7 = picture.OnScreen(new Point(250, 240));
                Assert.True(new Rect(picture.Bounds.Size).Contains(u7), $"U7 is at {u7}, off the picture.");
                touch.Release(picture, touch.Press(picture, u7), u7);
                window.UpdateLayout();
                Assert.Equal("U7", model.Selected?.Label);
                WholeScreen("13-inch, U7 chosen");

                // Upright: the bar, and U7's panel under the picture at its remembered size.
                Resize(1032, 1376);
                Assert.True(NavigationPage.GetHasNavigationBar(page));
                Assert.True(sheet.IsEffectivelyVisible);
                Assert.Equal(sheetUpright * layout.Bounds.Height, sheet.Bounds.Height, tolerance: 1);
                Assert.False(picture.FillsWidth);

                // An iPad mini sideways: the picture alone again, U7 still chosen.
                Resize(1133, 744);
                WholeScreen("mini");
                Assert.Equal("U7", model.Selected?.Label);
            }
            finally
            {
                window.Close();
                model.Dispose();
            }
        });
    }

    // The board layout, its picture not asked for - a test gives it one (PictureOfItsSize).
    private (SchematicViewModel Model, SchematicPage Page, Window Window) Open(PhoneSettings settings)
    {
        BoardFile board = Fixtures.Board();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        var model = new SchematicViewModel(data, new RecordingNavigator(), settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
        var page = new SchematicPage { DataContext = model };
        return (model, page, UiTest.ShowInPages(page));
    }

    // The headless platform makes every downloaded picture 1 by 1 pixel, which no component's
    // rectangle is on: the schematic gets one of a board's size, the fixture's rectangles on it.
    // Centring on a chosen component is at once, so a tap after it lands where it was aimed.
    private static ZoomImage PictureOfItsSize(SchematicPage page)
    {
        ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
        picture.GlideTime = TimeSpan.Zero;
        picture.Source = new WriteableBitmap(new PixelSize(1000, 800), new Vector(96, 96));
        Dispatcher.UIThread.RunJobs();
        return picture;
    }
}
