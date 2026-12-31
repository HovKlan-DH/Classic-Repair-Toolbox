using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Media.Imaging;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Controls;
using CRT.Mobile.Data;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The app's own navigation stack, tapped and swiped as a finger does: the first page's row to Settings, the
// theme the window turns to, what a tap gives, and the image viewer's swipes.
public sealed class MainViewTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    [Fact]
    public void The_settings_row_on_the_first_page_opens_settings()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                Assert.IsType<HardwareListPage>(main.CurrentPage);

                new Touch(window).Tap(MainViewTests.SettingsRow(main));

                Assert.IsType<SettingsPage>(main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Clear" in the top bar lets the component go and stays on the schematic (owner report,
    // 2026-12-11: it "also navigates to the overview on schematic images"): Clear is shorter than
    // the bar and stops short of the screen's edge, and a finger a little low, high or to its
    // right landed on the bar, which goes back. One tap each: two close together are a double tap.
    [Theory]
    [InlineData("on it")]
    [InlineData("low")]
    [InlineData("high")]
    [InlineData("right of it")]
    public void Clear_in_the_bar_lets_the_component_go_without_going_back(string where)
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                BoardFile board = Fixtures.Board();
                DataClient data = this.server.ClientCachingIn(this.cache.Path);
                var model = new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
                SchematicPage page = MainViewTests.Open<SchematicPage>(main, model);
                model.Select("U7");
                Dispatcher.UIThread.RunJobs();

                Button clear = page.FindControl<Button>("ClearButton")!;
                Border bar = main.GetVisualDescendants().OfType<Border>().Single(b => b.Name == "PART_NavigationBar");
                Point clearInBar = clear.TranslatePoint(default, bar)!.Value;
                double middleX = clear.Bounds.Width / 2;
                Point at = where switch
                {
                    "low" => new Point(middleX, bar.Bounds.Height - clearInBar.Y - 1),
                    "high" => new Point(middleX, 1 - clearInBar.Y),
                    "right of it" => new Point(bar.Bounds.Width - clearInBar.X - 1, clear.Bounds.Height / 2),
                    _ => new Point(middleX, clear.Bounds.Height / 2),
                };

                var touch = new Touch(window);
                touch.Release(clear, touch.Press(clear, at), at);

                Assert.Same(page, main.CurrentPage);
                Assert.Null(model.Selected);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Keep screen on" pauses the phone's Auto-Lock while a schematic is on the screen, or a
    // picture opened from it - and only then: back on the lists, the phone locks as it is set to.
    // The choice holds for the next schematic, and turned off there, the Auto-Lock is back.
    [Fact]
    public void Keep_screen_on_holds_while_a_schematic_or_a_picture_from_it_is_shown()
    {
        UiTest.Run(() =>
        {
            var paused = new List<bool>();
            AutoLock.Pause = paused.Add;
            (Window window, MainView main) = this.Start();

            try
            {
                BoardFile board = Fixtures.Board();
                DataClient data = this.server.ClientCachingIn(this.cache.Path);
                var touch = new Touch(window);

                SchematicPage page = MainViewTests.Open<SchematicPage>(main, new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board)));
                Assert.False(main.KeepsScreenOn);

                touch.Tap(page.FindControl<Button>("KeepScreenOnButton")!);
                Assert.True(main.KeepsScreenOn);

                // Back on the screen, it is said again: iOS's own screens set the Auto-Lock back
                // as they close.
                Task returned = main.ReturnedToScreenAsync();
                MainViewTests.WaitFor(() => returned.IsCompleted);
                Assert.Equal([true, true], paused);

                MainViewTests.Open<ImageViewerPage>(main, new ImageViewerViewModel(data, board, Fixtures.BoardTitle, "U7 | CPU | 6510", ComponentContent.ImagesOf(board, "U7", "PAL"), 1));
                Assert.True(main.KeepsScreenOn);

                _ = main.PopAsync();
                Dispatcher.UIThread.RunJobs();
                Assert.IsType<SchematicPage>(main.CurrentPage);
                Assert.True(main.KeepsScreenOn);

                _ = main.PopAsync();
                Dispatcher.UIThread.RunJobs();
                Assert.IsType<HardwareListPage>(main.CurrentPage);
                Assert.False(main.KeepsScreenOn);

                SchematicPage next = MainViewTests.Open<SchematicPage>(main, new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board)));
                Assert.True(main.KeepsScreenOn);

                touch.Tap(next.FindControl<Button>("KeepScreenOnButton")!);
                Assert.False(main.KeepsScreenOn);
                Assert.Equal([true, true, false, true, false], paused);
            }
            finally
            {
                AutoLock.Pause = _ => { };
                window.Close();
            }
        });
    }

    // Left of the bar's buttons, the bar still goes back.
    [Fact]
    public void A_tap_on_the_bar_left_of_Clear_still_goes_back()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                BoardFile board = Fixtures.Board();
                DataClient data = this.server.ClientCachingIn(this.cache.Path);
                var model = new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
                SchematicPage page = MainViewTests.Open<SchematicPage>(main, model);
                model.Select("U7");
                Dispatcher.UIThread.RunJobs();

                Border bar = main.GetVisualDescendants().OfType<Border>().Single(b => b.Name == "PART_NavigationBar");
                Button clear = page.FindControl<Button>("ClearButton")!;
                double clearLeft = clear.TranslatePoint(default, bar)!.Value.X;
                var at = new Point(clearLeft - 40, bar.Bounds.Height / 2);

                var touch = new Touch(window);
                touch.Release(bar, touch.Press(bar, at), at);

                Assert.NotSame(page, main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Send feedback" on the first page opens its page as "About" opens About (owner requests,
    // 2026-12-14 - it was a sheet sliding up over the app - and 2026-12-15, the row moved there
    // from Settings): under the same bar, its title in it and the back arrow, which goes back.
    [Fact]
    public void Send_feedback_opens_its_page_under_the_bar_as_About_does_and_back_leads_out()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                Page first = main.CurrentPage!;
                var touch = new Touch(window);
                Button row = main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "FeedbackRow");

                MainViewTests.ScrollTo(row);
                touch.Tap(row);

                FeedbackPage feedback = Assert.IsType<FeedbackPage>(main.CurrentPage);
                Assert.Equal(2, main.NavigationStack.Count);
                Assert.Contains(main.GetVisualDescendants().OfType<TextBlock>(), title => (title.Text ?? title.Inlines?.Text) == "Feedback" && title.IsEffectivelyVisible && !feedback.IsVisualAncestorOf(title));

                Button back = main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton");
                Assert.True(back.IsEffectivelyVisible);
                touch.Tap(back);

                Assert.Same(first, main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The iPad's window controls (WindowControls, found 2026-12-13 in the iPad simulator): they
    // covered the back arrow, and the feedback sheet's Cancel while the feedback was a sheet. The
    // arrow now starts right of them, the feedback page's too - asked again when the window's size
    // changes, as the controls come and go with the iPad's window modes; without them, where it
    // always did.
    [Fact]
    public void On_an_iPad_the_bars_start_right_of_its_window_controls()
    {
        UiTest.Run(() =>
        {
            double controls = 0;
            WindowControls.Width = () => controls;
            (Window window, MainView main) = this.Start();

            try
            {
                MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                Button back = main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton");
                double edge = back.TranslatePoint(default, window)!.Value.X;

                // The iPad put the app in a window, with its controls: the size changes with it.
                controls = 70;
                window.Width = 390;
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Assert.Equal(edge + 70, back.TranslatePoint(default, window)!.Value.X, precision: 3);

                // As Avalonia does on iOS, which the headless platform does not: the bar's padding
                // set to the safe area, the status bar above its row. That must not undo the room -
                // it did when the room was the bar's padding.
                Border bar = main.GetVisualDescendants().OfType<Border>().Single(border => border.Name == "PART_NavigationBar");
                bar.Padding = new Thickness(0, 32, 0, 0);
                window.UpdateLayout();

                Assert.Equal(edge + 70, back.TranslatePoint(default, window)!.Value.X, precision: 3);

                // The feedback, from the first page.
                _ = main.PopAsync();
                Dispatcher.UIThread.RunJobs();
                Button feedback = main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "FeedbackRow");
                MainViewTests.ScrollTo(feedback);
                new Touch(window).Tap(feedback);

                Assert.IsType<FeedbackPage>(main.CurrentPage);
                Assert.Equal(edge + 70, back.TranslatePoint(default, window)!.Value.X, precision: 3);
            }
            finally
            {
                WindowControls.Width = null;
                window.Close();
            }
        });
    }

    // The status bar (StatusBar, found 2026-12-16 in the 13" iPad simulator): turned sideways, iOS
    // gave a safe area 10 pt high under a status bar 32 pt high, and the bar's subtitle was drawn
    // under the status bar's date. The platform puts the difference back - asked again each time
    // the window turns or changes size, as the status bar comes and goes with them.
    [Fact]
    public void Turned_or_resized_the_app_asks_to_keep_every_page_below_the_status_bar()
    {
        UiTest.Run(() =>
        {
            int asked = 0;
            StatusBar.KeepBelow = () => asked++;
            (Window window, MainView main) = this.Start();

            try
            {
                MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                Dispatcher.UIThread.RunJobs();

                // Turned: width and height swapped.
                asked = 0;
                (window.Width, window.Height) = (window.Height, window.Width);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                Assert.True(asked > 0, "A turn did not ask to keep the pages below the status bar.");

                // An iPad's window made narrower.
                asked = 0;
                window.Width -= 100;
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                Assert.True(asked > 0, "A narrower window did not ask to keep the pages below the status bar.");
            }
            finally
            {
                StatusBar.KeepBelow = null;
                window.Close();
            }
        });
    }

    // *** "KEEP SCREEN ON" SAT ON THE IPAD'S BATTERY (found 2026-12-18 in the iPad simulators). *** An
    // iPad shows its status bar sideways too, where the schematic has no bar of its own - and the page
    // was never told that the top of the safe area, which the bar had kept to itself, was now its own
    // to keep clear of. Upright again the bar has it back, and the page must not add it a second time.
    [Fact]
    public void Sideways_on_an_iPad_what_is_over_the_picture_keeps_below_the_status_bar()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                // The same safe area upright and sideways, as on an iPad: no change of it tells anyone of the turn.
                main.SafeAreaPadding = new Thickness(0, 24, 0, 20);

                BoardFile board = Fixtures.Board();
                DataClient data = this.server.ClientCachingIn(this.cache.Path);
                var model = new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
                this.server.Offline = true;
                SchematicPage page = MainViewTests.Open<SchematicPage>(main, model);
                UiTest.WaitFor(() => model.Problem is not null);
                Control corner = page.FindControl<Control>("ScreenCorner")!;
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                StatusPanel status = page.FindControl<StatusPanel>("Status")!;
                Rect Where(Control control) => new(control.TranslatePoint(default, window)!.Value, control.Bounds.Size);
                Assert.Equal(new Thickness(0, 0, 0, 20), page.SafeAreaPadding);
                Size upright = new(window.Width, window.Height);

                // With a message at the top, as here without a connection, that keeps clear of it, and the picture is under it.
                (window.Width, window.Height) = (1180, 820);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();
                Assert.True(status.Bounds.Height > 0);
                Assert.Equal(24, Where(status).Top);
                Assert.Equal(Where(status).Bottom, Where(picture).Top);
                Assert.Equal(Where(picture).Top + 8, Where(page.FindControl<Control>("KeepScreenOnButton")!).Top);

                this.server.Offline = false;
                model.LoadCommand.Execute(null);
                UiTest.WaitFor(() => model is { Problem: null, IsLoading: false });

                for (int turn = 1; turn <= 2; turn++)
                {
                    (window.Width, window.Height) = (1180, 820);
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();

                    Assert.False(NavigationPage.GetHasNavigationBar(page));
                    Assert.Equal(new Thickness(0, 24, 0, 20), page.SafeAreaPadding);

                    // Kept clear of once, and the picture under the status bar still, to every edge.
                    Assert.Equal(new Rect(0, 0, 1180, 820), Where(picture));
                    Assert.Equal(8 + 24, Where(page.FindControl<Control>("KeepScreenOnButton")!).Top);
                    Assert.Equal(8 + 24, Where(page.FindControl<StackPanel>("OverPicture")!).Top);

                    (window.Width, window.Height) = (upright.Width, upright.Height);
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();

                    Assert.True(NavigationPage.GetHasNavigationBar(page));
                    Assert.Equal(new Thickness(0, 0, 0, 20), page.SafeAreaPadding);
                    Assert.Equal(new Thickness(8), corner.Margin);
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    [Fact]
    public void A_theme_tapped_in_settings_turns_the_app_at_once()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));

                new Touch(window).Tap(MainViewTests.ThemeButton(page, "Dark"));
                Assert.Equal(ThemeVariant.Dark, window.ActualThemeVariant);

                new Touch(window).Tap(MainViewTests.ThemeButton(page, "Light"));
                Assert.Equal(ThemeVariant.Light, window.ActualThemeVariant);
                Assert.Equal(AppTheme.Light, this.settings.Theme);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The start screen follows the app's theme (LaunchScreen): told it at the start and with every
    // theme tapped in Settings.
    [Fact]
    public void The_start_screen_is_told_the_theme_at_the_start_and_when_one_is_tapped()
    {
        UiTest.Run(() =>
        {
            var told = new List<string>();
            LaunchScreen.Follow = told.Add;
            this.settings.Theme = AppTheme.Light;
            Window? window = null;

            try
            {
                (window, MainView main) = this.Start();
                Assert.Contains(AppTheme.Light, told);

                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                told.Clear();
                new Touch(window).Tap(MainViewTests.ThemeButton(page, "Dark"));
                Assert.Equal([AppTheme.Dark], told);
            }
            finally
            {
                LaunchScreen.Follow = _ => { };
                window?.Close();
            }
        });
    }

    // *** "SYSTEM" CHOSEN ON ANDROID AFTER DARK LEFT THE APP DARK ON A LIGHT PHONE (code review,
    // 2026-12-29). *** The phone gives its own mode back to the app a moment after it is chosen, and
    // Avalonia does not hear of it: the platform tells (PhoneTheme), then and at each turn - and a
    // theme chosen stays whatever the phone does. Off the screen it is not asked.
    [Fact]
    public void System_follows_the_phone_as_the_platform_tells_of_it()
    {
        UiTest.Run(() =>
        {
            bool phoneIsDark = true;
            PhoneTheme.IsDark = () => phoneIsDark;
            this.settings.Theme = AppTheme.Dark;
            Window? window = null;

            try
            {
                (window, MainView main) = this.Start();
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));

                new Touch(window).Tap(MainViewTests.ThemeButton(page, "System"));
                PhoneIs(dark: false);
                Assert.Equal(ThemeVariant.Light, window.ActualThemeVariant);
                PhoneIs(dark: true);
                Assert.Equal(ThemeVariant.Dark, window.ActualThemeVariant);

                new Touch(window).Tap(MainViewTests.ThemeButton(page, "Light"));
                PhoneIs(dark: true);
                Assert.Equal(ThemeVariant.Light, window.ActualThemeVariant);
            }
            finally
            {
                PhoneTheme.IsDark = () => null;
                window?.Close();
            }

            void PhoneIs(bool dark)
            {
                phoneIsDark = dark;
                PhoneTheme.Turn();
            }
        });
    }

    // Counted only while the app is on the screen (UsageReporter.Stop): it starts as the app comes to
    // a screen, rests in the background and as the screen goes, and goes on when the app is back.
    [Fact]
    public void The_usage_statistics_rest_while_the_app_is_off_the_screen()
    {
        using var server = new UsageServer();
        UsageReporter usage = server.Reporter(this.settings);

        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(usage);

            try
            {
                MainViewTests.WaitFor(() => OnScreen() && server.Posts.Count == 1);

                main.LeftScreen();
                MainViewTests.WaitFor(() => !OnScreen());
                _ = main.ReturnedToScreenAsync();
                MainViewTests.WaitFor(OnScreen);

                window.Content = null;
                MainViewTests.WaitFor(() => !OnScreen());
                window.Content = main;
                MainViewTests.WaitFor(OnScreen);
                Assert.Single(server.Posts);
            }
            finally
            {
                window.Close();
            }
        });

        bool OnScreen() => server.Waits.Pending(UsageReporter.RetryInterval) == 1;
    }

    // Where the phone's app gives a tap's click and vibration by hand (TapFeedback.ByHand, Android),
    // every button gives both, once - the bar's back arrow and the popup's two as well - and Avalonia
    // none beside it.
    [Fact]
    public void Given_by_hand_every_button_clicks_and_vibrates_once()
    {
        (this.settings.TapSound, this.settings.TapVibration) = (true, true);

        UiTest.Run(() =>
        {
            using var given = new GivenByHand();
            (Window window, MainView main) = this.Start();

            try
            {
                // Settings counts what is saved as it opens, once: with the list not saved yet - a busy
                // machine - there was nothing to delete, and its row stayed off (2026-12-30).
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);

                var touch = new Touch(window);
                Assert.Equal(FeedbackType.None, PlatformFeedback.GetFeedbackType(MainViewTests.SettingsRow(main)));
                touch.Tap(MainViewTests.SettingsRow(main));
                Assert.Equal(1, Both());

                Button row = ((SettingsPage)main.CurrentPage!).FindControl<Button>("DeleteDataRow")!;
                MainViewTests.WaitFor(() => row.IsEffectivelyEnabled);
                MainViewTests.ScrollTo(row);
                touch.Tap(row);
                Assert.Equal(2, Both());
                Button cancel = MainViewTests.Popup(main).FindControl<Button>("CancelButton")!;
                Assert.Equal(FeedbackType.None, PlatformFeedback.GetFeedbackType(cancel));
                touch.Tap(cancel);
                Assert.Equal(3, Both());
                MainViewTests.WaitFor(() => MainViewTests.PopupOrNone(main) is null);

                touch.Tap(main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton"));
                Assert.Equal(4, Both());
            }
            finally
            {
                window.Close();
            }

            // How many taps so far, each having given both.
            int Both()
            {
                Assert.All(given.Taps, tap => Assert.Equal("click and vibration", tap));
                return given.Taps.Count;
            }
        });
    }

    // Given by hand too, a list pulled far enough to refresh vibrates once and never clicks.
    [Fact]
    public void Given_by_hand_a_list_pulled_down_vibrates_alone()
    {
        (this.settings.TapSound, this.settings.TapVibration) = (true, true);

        UiTest.Run(() =>
        {
            using var given = new GivenByHand();
            (Window window, MainView main) = this.Start();

            try
            {
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);
                PullToRefresh pull = main.CurrentPage!.GetVisualDescendants().OfType<PullToRefresh>().Single();
                var touch = new Touch(window);
                var from = new Point(100, 100);
                var finger = touch.Press(pull, from);

                for (int down = 10; down <= 200; down += 10)
                    touch.Move(pull, finger, from + new Vector(0, down));

                Assert.Equal(["vibration"], given.Taps);
                touch.Release(pull, finger, from + new Vector(0, 200));
            }
            finally
            {
                window.Close();
            }
        });
    }

    [Fact]
    public void The_theme_chosen_is_on_when_the_app_starts()
    {
        UiTest.Run(() =>
        {
            this.settings.Theme = AppTheme.Dark;
            (Window window, _) = this.Start();

            try
            {
                Assert.Equal(ThemeVariant.Dark, window.ActualThemeVariant);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** ANDROID'S BARS KEPT THE COLORS OF THE THEME THE APP STARTED IN, AND THE CLOCK AND THE BACK
    // BUTTON WENT UNREADABLE (2026-12-29). *** Android tints them with its window's ground (WindowGround),
    // so that is told at the start and each time the theme turns - as the phone's own does by itself in
    // the evening, with the app open.
    [Fact]
    public void The_phones_window_is_told_the_apps_ground_at_the_start_and_as_the_theme_turns()
    {
        UiTest.Run(() =>
        {
            var told = new List<Color>();
            WindowGround.Follow = told.Add;
            this.settings.Theme = AppTheme.Dark;
            Window? window = null;

            try
            {
                (window, MainView main) = this.Start();
                Assert.Equal(MainViewTests.Ground(main, ThemeVariant.Dark), told[^1]);

                window.RequestedThemeVariant = ThemeVariant.Light;
                Assert.Equal(MainViewTests.Ground(main, ThemeVariant.Light), told[^1]);

                window.RequestedThemeVariant = ThemeVariant.Dark;
                Assert.Equal(MainViewTests.Ground(main, ThemeVariant.Dark), told[^1]);
            }
            finally
            {
                WindowGround.Follow = _ => { };
                window?.Close();
            }
        });
    }

    // The color every page is drawn on in that theme.
    private static Color Ground(MainView main, ThemeVariant theme) =>
        main.TryFindResource("Bg", theme, out object? found) && found is ISolidColorBrush ground
            ? ground.Color
            : throw new InvalidOperationException($"The {theme} theme has no Bg.");

    // *** WITH BOTH SWITCHES OFF, A TAP STILL CLICKED AND VIBRATED ON THE IPHONE (2026-12-11). ***
    // Avalonia gives every Button its own click and vibration by default on iOS. So: no button
    // and no schematic has any while the switches are off - the first page's Settings row neither.
    [Fact]
    public void With_both_switches_off_nothing_clicks_or_vibrates()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                Assert.Equal(FeedbackType.None, PlatformFeedback.GetFeedbackType(MainViewTests.SettingsRow(main)));
                Assert.Equal(FeedbackType.None, PlatformFeedback.GetFeedbackType(MainViewTests.ShowPicture(main)));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Owner requests, 2026-12-14: Storage's "Delete downloaded data" asks first "as a popup" - over
    // the whole window, the navigation bar too, which a finger on it then does not reach - and
    // Delete deletes it all: the row then says nothing is left, and cannot be tapped. The popup's
    // buttons click or vibrate as Settings chose, as every button in the app does.
    [Fact]
    public void Delete_downloaded_data_asks_in_a_popup_and_delete_deletes_it_all()
    {
        this.settings.TapVibration = true;

        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);
                Assert.NotEmpty(this.cache.AllFiles());
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                TextBlock saved = page.FindControl<TextBlock>("SavedDataText")!;
                Button row = page.FindControl<Button>("DeleteDataRow")!;
                MainViewTests.WaitFor(() => saved.Text is not null);
                Assert.NotEqual("0 bytes", saved.Text);
                Assert.True(row.IsEffectivelyEnabled);
                var touch = new Touch(window);

                MainViewTests.ScrollTo(row);
                touch.Tap(row);

                AlertPopup alert = MainViewTests.Popup(main);
                Assert.Equal(window.Bounds.Size, alert.Bounds.Size);
                Assert.Equal(
                    ["Delete downloaded data?", $"This deletes {saved.Text} from this device. What you open next downloads again.", "Cancel", "Delete"],
                    alert.GetVisualDescendants().OfType<TextBlock>().Select(text => text.Text));
                Button delete = alert.FindControl<Button>("ActionButton")!;
                Assert.Equal(FeedbackType.Haptic, PlatformFeedback.GetFeedbackType(delete));
                Assert.Equal(FeedbackType.Haptic, PlatformFeedback.GetFeedbackType(alert.FindControl<Button>("CancelButton")!));

                touch.Tap(main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton"));
                Assert.Same(page, main.CurrentPage);
                Assert.NotEmpty(this.cache.AllFiles());

                touch.Tap(delete);
                MainViewTests.WaitFor(() => saved.Text == "0 bytes");

                Assert.Empty(this.cache.AllFiles());
                Assert.Null(MainViewTests.PopupOrNone(main));
                Assert.False(row.IsEffectivelyEnabled);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Cancel leaves the data as it was, and takes the popup away. Asked again, it covers the window
    // again - its overlay layer sized by the first popup now - and turned sideways, the window as it
    // turns.
    [Fact]
    public void Delete_downloaded_data_cancelled_leaves_it_as_it_was()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);
                int files = this.cache.AllFiles().Length;
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                Button row = page.FindControl<Button>("DeleteDataRow")!;
                MainViewTests.WaitFor(() => row.IsEffectivelyEnabled);
                var touch = new Touch(window);

                MainViewTests.ScrollTo(row);
                touch.Tap(row);
                touch.Tap(MainViewTests.Popup(main).FindControl<Button>("CancelButton")!);
                Dispatcher.UIThread.RunJobs();

                Assert.Null(MainViewTests.PopupOrNone(main));
                Assert.True(row.IsEffectivelyEnabled);
                Assert.Equal(files, this.cache.AllFiles().Length);

                touch.Tap(row);
                Assert.Equal(window.Bounds.Size, MainViewTests.Popup(main).Bounds.Size);
                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                Assert.Equal(new Size(800, 400), MainViewTests.Popup(main).Bounds.Size);
                touch.Tap(MainViewTests.Popup(main).FindControl<Button>("CancelButton")!);
                Dispatcher.UIThread.RunJobs();
                Assert.Null(MainViewTests.PopupOrNone(main));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Usage statistics turned off with a tap: what still waits to be sent is deleted at once.
    [Fact]
    public void The_usage_switch_tapped_off_deletes_what_waits_to_be_sent()
    {
        string outbox = Path.Combine(this.cache.Path, "board-views.json");
        File.WriteAllText(outbox, "{\"waiting\":[{\"boardId\":\"Commodore/C64/250407\",\"viewedUtc\":\"2026-12-11T12:00:00+00:00\"}]}");
        using var server = new UsageServer { Offline = true };   // or it would have been sent as the app came to the screen
        UsageReporter usage = server.Reporter(this.settings, outbox);

        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(usage);

            try
            {
                Assert.True(usage.HasWaiting);
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                ToggleSwitch usageSwitch = page.FindControl<ToggleSwitch>("UsageSwitch")!;
                Assert.True(usageSwitch.IsChecked);

                new Touch(window).Tap(usageSwitch);

                Assert.False(this.settings.SendUsage);
                Assert.False(File.Exists(outbox));
                Assert.False(usage.HasWaiting);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A SWITCH TAPPED GAVE NOTHING ITSELF ON THE OWNER'S GALAXY A17 (2026-12-31), *** nor did a theme:
    // the setting it changes had the feedback put on every button anew, and it was not there yet as that
    // very tap asked for its own. Avalonia's was gone for that moment too, and a button's own default is
    // both. So the tap that changes a setting gives what the settings now say, whoever gives it.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void The_tap_that_changes_a_setting_gives_what_is_on_from_then(bool byHand)
    {
        UiTest.Run(() =>
        {
            using GivenByHand? given = byHand ? new GivenByHand() : null;
            (Window window, MainView main) = this.Start();

            try
            {
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                var avalonia = new List<FeedbackType>();
                page.AddHandler(Button.ClickEvent, (_, e) => avalonia.Add(PlatformFeedback.GetFeedbackType((InputElement)e.Source!)), handledEventsToo: true);
                var touch = new Touch(window);

                touch.Tap(page.FindControl<ToggleSwitch>("VibrationSwitch")!);
                touch.Tap(page.FindControl<ToggleSwitch>("SoundSwitch")!);
                touch.Tap(MainViewTests.ThemeButton(page, "Dark"));
                touch.Tap(page.FindControl<ToggleSwitch>("VibrationSwitch")!);
                touch.Tap(page.FindControl<ToggleSwitch>("SoundSwitch")!);

                Assert.Equal(
                    byHand
                        ? [FeedbackType.None, FeedbackType.None, FeedbackType.None, FeedbackType.None, FeedbackType.None]
                        : [FeedbackType.Haptic, FeedbackType.Auto, FeedbackType.Auto, FeedbackType.Sound, FeedbackType.None],
                    avalonia);

                if (given is not null)
                    Assert.Equal(["vibration", "click and vibration", "click and vibration", "click"], given.Taps);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A switch tapped on puts its feedback on every button and the schematic, that very tap on.
    [Fact]
    public void A_switch_tapped_on_gives_every_tap_its_click_or_vibration()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                SettingsPage page = MainViewTests.Open<SettingsPage>(main, new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path)));
                ToggleSwitch vibration = page.FindControl<ToggleSwitch>("VibrationSwitch")!;
                ToggleSwitch sound = page.FindControl<ToggleSwitch>("SoundSwitch")!;

                new Touch(window).Tap(vibration);
                Assert.True(this.settings.TapVibration);
                Assert.Equal(FeedbackType.Haptic, PlatformFeedback.GetFeedbackType(sound));

                new Touch(window).Tap(sound);
                Assert.True(this.settings.TapSound);
                Assert.Equal(FeedbackType.Auto, PlatformFeedback.GetFeedbackType(MainViewTests.ThemeButton(page, "Dark")));

                new Touch(window).Tap(vibration);
                Assert.Equal(FeedbackType.Sound, PlatformFeedback.GetFeedbackType(MainViewTests.ShowPicture(main)));

                // A changelog line's link too (2026-12-11: it opened without a sound).
                AboutPage about = MainViewTests.Open<AboutPage>(main, new AboutViewModel(main));
                Assert.Equal(FeedbackType.Sound, PlatformFeedback.GetFeedbackType(about.FindControl<ItemsControl>("ChangelogList")!));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** ON THE IPHONE A SWIPE ON THE BAR UNDER A PICTURE DID NOTHING (2026-12-11). ***
    // The swipe-back's recogniser took the finger once it had gone 5 points sideways, before the
    // bar knew it for a swipe, and nothing else heard it lift. So: a finger moving a couple of
    // points at a time, as a real one does, started on the bar, on its notes and on a button -
    // it goes to the next or the one before, the button does not click as well, and a swipe to
    // the right does not leave the page, as it does on every other page.
    [Fact]
    public void A_swipe_anywhere_on_the_image_viewers_bar_goes_to_the_next_or_previous_picture()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            BoardFile board = Fixtures.Board();
            var viewer = new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", ComponentContent.ImagesOf(board, "U7", "PAL"), 1);

            try
            {
                Assert.True(main.IsGestureEnabled);
                ImageViewerPage page = MainViewTests.Open<ImageViewerPage>(main, viewer);
                Assert.False(main.IsGestureEnabled);
                Border bar = page.FindControl<Border>("InfoBar")!;
                var touch = new Touch(window);

                MainViewTests.Swipe(touch, bar, new Point(bar.Bounds.Width / 2, 20), -80);
                Assert.Equal(2, viewer.Index);

                SelectableTextBlock note = bar.GetVisualDescendants().OfType<SelectableTextBlock>().First();
                MainViewTests.Swipe(touch, note, new Point(4, note.Bounds.Height / 2), 80);
                Assert.Equal(1, viewer.Index);

                Button previous = bar.GetVisualDescendants().OfType<Button>().Single(b => Equals(b.Content, "‹ Previous"));
                MainViewTests.Swipe(touch, previous, new Point(previous.Bounds.Width / 2, previous.Bounds.Height / 2), -80);
                Assert.Equal(2, viewer.Index);

                MainViewTests.Swipe(touch, bar, new Point(bar.Bounds.Width / 2, 20), 80);
                MainViewTests.Swipe(touch, bar, new Point(bar.Bounds.Width / 2, 20), 80);
                Assert.Equal(0, viewer.Index);
                Assert.Same(page, main.CurrentPage);

                _ = main.PopAsync();
                Dispatcher.UIThread.RunJobs();
                Assert.True(main.IsGestureEnabled);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A SECOND FINGER ON THE BAR TOOK THE SWIPE OVER (2026-12-11). *** The first finger's lift
    // was then ignored, and the picture stayed pushed aside where it had drawn it.
    [Fact]
    public void A_second_finger_on_the_bar_does_not_take_a_swipe_over()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            BoardFile board = Fixtures.Board();
            var viewer = new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", ComponentContent.ImagesOf(board, "U7", "PAL"), 1);

            try
            {
                ImageViewerPage page = MainViewTests.Open<ImageViewerPage>(main, viewer);
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Border bar = page.FindControl<Border>("InfoBar")!;
                MainViewTests.WaitFor(() => picture.Source is not null);
                double before = picture.OnScreen(default).X;

                var touch = new Touch(window);
                var from = new Point(bar.Bounds.Width / 2, 20);
                var finger = touch.Press(bar, from);

                // Past where the bar takes the finger, short of a step: the picture slides back.
                for (int step = 1; step <= 15; step++)
                    touch.Move(bar, finger, from - new Vector(2 * step, 0));

                Assert.Equal(before - 30, picture.OnScreen(default).X, precision: 3);

                var second = touch.Press(bar, from + new Vector(40, 0));
                touch.Release(bar, finger, from - new Vector(30, 0));
                touch.Release(bar, second, from + new Vector(40, 0));

                // A finger on the picture ends its slide where it was going.
                touch.Tap(picture);
                Assert.Equal(before, picture.OnScreen(default).X, precision: 3);
                Assert.Equal(1, viewer.Index);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** A SWIPE ON THE BAR THAT THE SYSTEM CANCELLED LEFT THE PICTURE PUSHED ASIDE (2026-12-11). ***
    // Notification Center pulled down mid-swipe: the finger's lift never came, and the picture
    // stayed where the finger had drawn it - the next pictures too. It slides back.
    [Fact]
    public void A_swipe_on_the_bar_that_loses_the_finger_lets_the_picture_back()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            BoardFile board = Fixtures.Board();
            var viewer = new ImageViewerViewModel(this.server.ClientCachingIn(this.cache.Path), board, Fixtures.BoardTitle, "U7 | CPU | 6510", ComponentContent.ImagesOf(board, "U7", "PAL"), 1);

            try
            {
                ImageViewerPage page = MainViewTests.Open<ImageViewerPage>(main, viewer);
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Border bar = page.FindControl<Border>("InfoBar")!;
                MainViewTests.WaitFor(() => picture.Source is not null);
                double before = picture.OnScreen(default).X;

                IPointer? pointer = null;
                bar.AddHandler(InputElement.PointerPressedEvent, (_, e) => pointer = e.Pointer, RoutingStrategies.Tunnel, handledEventsToo: true);
                var touch = new Touch(window);
                var from = new Point(bar.Bounds.Width / 2, 20);
                var finger = touch.Press(bar, from);

                for (int step = 1; step <= 30; step++)
                    touch.Move(bar, finger, from - new Vector(2 * step, 0));

                Assert.Equal(before - 60, picture.OnScreen(default).X, precision: 3);

                pointer!.Capture(null);
                Dispatcher.UIThread.RunJobs();

                // A finger on the picture ends its slide where it was going.
                touch.Tap(picture);
                Assert.Equal(before, picture.OnScreen(default).X, precision: 3);
                Assert.Equal(1, viewer.Index);
                touch.Release(bar, finger, from);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "I want the entire headline (not only the left-arrow) to go back" (owner request,
    // 2026-12-11): a tap on a page's title goes back to the page before; on the first page,
    // which has none, it does nothing.
    [Fact]
    public void A_tap_on_the_title_at_the_top_goes_back()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                Page first = main.CurrentPage!;
                var touch = new Touch(window);
                touch.Tap(MainViewTests.Title(main, "Classic Repair Toolbox"));
                Assert.Same(first, main.CurrentPage);

                _ = main.PushAsync(new ContentPage { Header = "Top (replica)" }, transition: null);
                Dispatcher.UIThread.RunJobs();

                touch.Tap(MainViewTests.Title(main, "Top (replica)"));
                Dispatcher.UIThread.RunJobs();
                Assert.Same(first, main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The image viewer's title is the component's whole name, and the longest shipped one ran
    // past the edge of a 375-point iPhone (2026-12-11): a title shrinks until it fits, and one
    // that fits keeps its size.
    [Fact]
    public void A_long_title_shrinks_to_fit_the_bar_and_a_short_one_keeps_its_size()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            window.Width = 375;
            main.UpdateLayout();

            // The headless platform's letters are far wider than a phone's: a short title here is
            // two letters.
            try
            {
                MainViewTests.PushTitled(main, "U7");
                Assert.Equal(1, MainViewTests.ScaleOf(MainViewTests.Title(main, "U7")), 3);

                const string longest = "RP3 | Resistor pack | 68Ω, 8pin 4 pair isolated";
                MainViewTests.PushTitled(main, longest);

                TextBlock title = MainViewTests.Title(main, longest);
                Viewbox fitted = title.FindAncestorOfType<Viewbox>()!;
                Assert.InRange(MainViewTests.ScaleOf(title), 0.01, 0.99);
                Assert.InRange(fitted.TranslatePoint(new Point(fitted.Bounds.Width, 0), main)!.Value.X, 0, 375);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Two lines (board should be smaller text)" (owner request, 2026-12-11): a page on a board
    // says it over its title - the smaller line first, as it "comes prior to the other
    // information" - both inside the bar; a page on no board has its title alone, at the bar's
    // own size.
    [Fact]
    public void A_page_on_a_board_says_it_over_its_title_in_smaller_text()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                MainViewTests.PushTitled(main, "Board layout", Fixtures.BoardTitle);
                TextBlock title = MainViewTests.Title(main, "Board layout");
                TextBlock board = MainViewTests.Title(main, Fixtures.BoardTitle);
                Assert.True(board.FontSize < title.FontSize, $"The board's line is {board.FontSize} points, the title {title.FontSize}.");
                Border bar = main.GetVisualDescendants().OfType<Border>().Single(b => b.Name == "PART_NavigationBar");
                double boardTop = board.TranslatePoint(default, bar)!.Value.Y;
                double boardBottom = board.TranslatePoint(new Point(0, board.Bounds.Height), bar)!.Value.Y;
                double titleTop = title.TranslatePoint(default, bar)!.Value.Y;
                double titleBottom = title.TranslatePoint(new Point(0, title.Bounds.Height), bar)!.Value.Y;
                Assert.True(titleTop >= boardBottom - 1, $"The board's line is at {boardTop}-{boardBottom}, the title at {titleTop}-{titleBottom}.");
                Assert.InRange(boardTop, 0, bar.Bounds.Height);
                Assert.InRange(titleBottom, 0, bar.Bounds.Height);

                MainViewTests.PushTitled(main, "Settings");
                TextBlock alone = MainViewTests.Title(main, "Settings");
                Assert.True(alone.FontSize > title.FontSize, $"A title alone is {alone.FontSize} points, one over a board {title.FontSize}.");
                Assert.DoesNotContain(main.GetVisualDescendants().OfType<TextBlock>(), block => block.IsEffectivelyVisible && block.Classes.Contains("subtitle"));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Back on the screen after days in the background (2026-12-13): the first page's list is asked
    // for again, wherever in the app the person is, and a hardware published meanwhile shows.
    [Fact]
    public void Back_on_the_screen_the_hardware_list_is_asked_for_again()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var list = (HardwareListViewModel)main.CurrentPage!.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);
                MainViewTests.PushTitled(main, "Settings");
                this.server.Put(DataTree.MainFilePath, Fixtures.MainJsonWithVic20());

                Task returned = main.ReturnedToScreenAsync();
                MainViewTests.WaitFor(() => returned.IsCompleted);

                Assert.Equal(["VIC-20", "Commodore 64", "ZX Spectrum 16K/48K"], list.Hardware.Select(h => h.Name));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The list pulled down by a finger, as an iPhone's own lists are (2026-12-13): asked for again,
    // the row the finger went down on not opened.
    [Fact]
    public void A_finger_pulling_the_list_down_asks_for_it_again()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var page = (HardwareListPage)main.CurrentPage!;
                var list = (HardwareListViewModel)page.DataContext!;
                MainViewTests.WaitFor(() => list.Hardware.Count == 2);
                this.server.Put(DataTree.MainFilePath, Fixtures.MainJsonWithVic20());
                ScrollViewer scroller = page.GetVisualDescendants().OfType<ScrollViewer>().First();
                var touch = new Touch(window);

                var from = new Point(scroller.Bounds.Width / 2, 20);
                var finger = touch.Press(scroller, from);

                for (int step = 1; step <= 100; step++)
                    touch.Move(scroller, finger, from + new Vector(0, 2 * step));

                touch.Release(scroller, finger, from + new Vector(0, 200));
                MainViewTests.WaitFor(() => list.Hardware.Count == 3);

                Assert.Same(page, main.CurrentPage);
                Assert.Equal("VIC-20", list.Hardware[0].Name);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // How much smaller than its own size a page's title is drawn.
    private static double ScaleOf(TextBlock title) => title.FindAncestorOfType<Viewbox>()!.Bounds.Width / title.Bounds.Width;

    // A page with this title - and this board under it - on top.
    private static void PushTitled(MainView main, string title, string? subtitle = null)
    {
        _ = main.PushAsync(new ContentPage { Header = new Titled(title, subtitle) }, transition: null);
        Dispatcher.UIThread.RunJobs();
        main.UpdateLayout();
    }

    // The app as it starts - its first page pushed - in a phone-sized window, without the pages'
    // slide, which headless time never finishes.
    private (Window Window, MainView Main) Start(UsageReporter? usage = null)
    {
        var main = new MainView(this.server.ClientCachingIn(this.cache.Path), this.settings, new FeedbackServer().Sender(), usage ?? UsageServer.Off(this.settings)) { PageTransition = null, ModalTransition = null };
        var window = new Window { Width = 400, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return (window, main);
    }

    private static T Open<T>(MainView main, PageViewModel page)
        where T : Page
    {
        _ = main.OpenAsync(page);
        Dispatcher.UIThread.RunJobs();
        return Assert.IsType<T>(main.CurrentPage);
    }

    // Scrolled to, as a finger would before tapping a row further down a page than the window
    // shows - Settings' "Send feedback" since its data section came (2026-12-13).
    private static void ScrollTo(Control row)
    {
        row.BringIntoView();
        Dispatcher.UIThread.RunJobs();
    }

    // The popup asking first (MainView.ConfirmAsync), over the window - or none.
    private static AlertPopup? PopupOrNone(MainView main) =>
        OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>().SingleOrDefault();

    private static AlertPopup Popup(MainView main) =>
        MainViewTests.PopupOrNone(main) ?? throw new InvalidOperationException("No popup is open.");

    // A schematic on a page of its own, as the schematic page shows one.
    // A page with a picture on top - titled, as every page of the app is (its view model), which the
    // bar draws: the first page has none, so the bar appears with this one.
    private static ZoomImage ShowPicture(MainView main)
    {
        var picture = new ZoomImage { Source = new WriteableBitmap(new PixelSize(40, 40), new Vector(96, 96)) };
        _ = main.PushAsync(new ContentPage { Header = new Titled("Picture", null), Content = picture }, transition: null);
        Dispatcher.UIThread.RunJobs();
        return picture;
    }

    private static Button SettingsRow(MainView main) =>
        main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "SettingsRow");

    // A theme's row in Settings: the row holding the theme's name.
    private static Button ThemeButton(SettingsPage page, string theme) =>
        page.GetVisualDescendants().OfType<Button>()
            .Single(button => button.GetVisualDescendants().OfType<TextBlock>().Any(text => text.Text == theme));

    // Until it holds, with the dispatcher running - a picture coming from the (fake) server.
    private static void WaitFor(Func<bool> condition)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();

        while (!condition())
        {
            Assert.True(clock.Elapsed < TimeSpan.FromSeconds(10), "Waited 10 seconds.");
            Thread.Sleep(10);
            Dispatcher.UIThread.RunJobs();
        }
    }

    // A finger from the point, `across` points sideways two at a time, and lifted.
    private static void Swipe(Touch touch, Control on, Point from, double across)
    {
        var finger = touch.Press(on, from);
        int steps = (int)Math.Abs(across / 2);

        for (int step = 1; step <= steps; step++)
            touch.Move(on, finger, from + new Vector(across * step / steps, 0));

        touch.Release(on, finger, from + new Vector(across, 0));
    }

    // The page's title, at the top.
    // A title is runs of text (DividedTitle), not a TextBlock's Text.
    private static TextBlock Title(MainView main, string text) =>
        main.GetVisualDescendants().OfType<TextBlock>().First(block => (block.Text ?? block.Inlines?.Text) == text && block.IsEffectivelyVisible);

    private sealed class Titled(string title, string? subtitle) : PageViewModel
    {
        public override string Title => title;

        public override string? Subtitle => subtitle;

        protected override Task LoadCoreAsync() => Task.CompletedTask;
    }
}
