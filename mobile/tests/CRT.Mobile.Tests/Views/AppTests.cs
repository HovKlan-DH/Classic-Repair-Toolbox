using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The app as a whole - MainView, and the page it chooses for each step - tapped as a finger does,
// from its first page. Each page on its own is in its own tests.
public sealed class AppTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // The way into a schematic: the hardware, then its board, then the schematic, each page on the
    // one chosen - and the back arrow out again the same way.
    [Fact]
    public void A_hardware_a_board_and_a_schematic_open_in_turn_and_back_leads_out_the_same_way()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);

                AppTests.TapRow(touch, main, "Commodore 64");
                BoardListPage boards = AppTests.PageAfter<BoardListPage>(main);
                Assert.Equal("Commodore 64", AppTests.ModelOf(main).Title);

                AppTests.TapRow(touch, main, "250407 (long board)");
                BoardPage board = AppTests.PageAfter<BoardPage>(main);
                Assert.Equal(("250407 (long board)", "Commodore 64"), (AppTests.ModelOf(main).Title, AppTests.ModelOf(main).Subtitle));

                AppTests.TapRow(touch, main, "Schematics 1 of 2");
                AppTests.PageAfter<SchematicPage>(main);
                Assert.Equal(("Schematics 1 of 2", Fixtures.BoardTitle), (AppTests.ModelOf(main).Title, AppTests.ModelOf(main).Subtitle));

                Button back = AppTests.BackArrow(main);
                touch.Tap(back);
                Assert.Same(board, AppTests.PageAfter<BoardPage>(main));
                touch.Tap(back);
                Assert.Same(boards, AppTests.PageAfter<BoardListPage>(main));
                touch.Tap(back);
                AppTests.PageAfter<HardwareListPage>(main);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A page asked for while another still slides in - a second row tapped quickly after the
    // first - is let go unopened: only the first page opens, and the second never loads (Settings
    // would count the phone's data for nobody). With the pages' slide on, as on the phone.
    [Fact]
    public void A_page_asked_for_while_another_slides_in_is_let_go_unloaded()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(slides: true);

            try
            {
                AppTests.PageAfter<HardwareListPage>(main);
                UiTest.Pass(TimeSpan.FromMilliseconds(500));
                var about = new AboutViewModel(main);
                var late = new SettingsViewModel(main, this.settings, this.server.ClientCachingIn(this.cache.Path));

                // The first page's own opening waits for its slide, which the test platform never
                // finishes: not waited for.
                _ = main.OpenAsync(about);
                Task second = main.OpenAsync(late);
                UiTest.WaitFor(() => second.IsCompleted);

                Assert.IsType<AboutPage>(main.CurrentPage);
                Assert.Same(about, main.CurrentPage!.DataContext);
                Assert.Equal(2, main.NavigationStack.Count);
                UiTest.Pass(TimeSpan.FromMilliseconds(300));
                Assert.Null(late.SavedData);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The About row, then a licence's text - and back out to the first page.
    [Fact]
    public void About_and_a_licence_open_in_turn_from_the_first_page_and_back_leads_out()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);

                AppTests.TapRow(touch, main, "About");
                AppTests.PageAfter<AboutPage>(main);

                AppTests.TapRow(touch, main, "Licences");
                AppTests.TapRow(touch, main, "Classic Repair Toolbox for iPhone and iPad");
                AppTests.PageAfter<LicencePage>(main);
                Assert.Equal("Classic Repair Toolbox for iPhone and iPad", AppTests.ModelOf(main).Title);

                Button back = AppTests.BackArrow(main);
                touch.Tap(back);
                AppTests.PageAfter<AboutPage>(main);
                touch.Tap(back);
                AppTests.PageAfter<HardwareListPage>(main);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Nothing is on the phone when the app is installed: started without a connection, the first
    // page says why it is empty, and "Try again", once the connection is back, fills it. Back on
    // the screen later without a connection, the list stays as the phone saved it, and says so
    // over it.
    [Fact]
    public void Started_without_a_connection_the_app_says_so_and_Try_again_fills_it_once_back()
    {
        this.server.Offline = true;

        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);
                Page first = main.CurrentPage!;
                UiTest.WaitFor(() => AppTests.ShownText(first, "Could not reach classic-repair-toolbox.dk. Check the connection, and try again."));
                Button again = first.GetVisualDescendants().OfType<Button>().Single(button => button.Content as string == "Try again");
                Assert.True(again.IsEffectivelyVisible);
                Assert.Null(AppTests.Row(first, "Commodore 64"));

                this.server.Offline = false;
                touch.Tap(again);
                UiTest.WaitFor(() => AppTests.Row(first, "Commodore 64") is not null);
                Assert.False(again.IsEffectivelyVisible);

                // Back on the screen later, without a connection.
                this.server.Offline = true;
                _ = main.ReturnedToScreenAsync();
                UiTest.WaitFor(() => AppTests.ShownText(first, PageViewModel.NoConnectionNotice));
                Assert.NotNull(AppTests.Row(first, "Commodore 64"));
                Assert.False(again.IsEffectivelyVisible);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // On the iPhone a file opens in Quick Look and a link in Safari, through the iOS app's own
    // opener (PlatformOpener) - Avalonia's own launcher shows no file there. A component's
    // datasheet and its web page, tapped in the app, reach it: the file downloaded first, and
    // shown under its name.
    [Fact]
    public void A_components_file_and_link_tapped_go_to_the_phones_own_opener()
    {
        var opener = new RecordingOpener();

        UiTest.Run(() =>
        {
            PlatformOpener.Current = opener;
            (Window window, MainView main) = this.Start();

            try
            {
                BoardFile board = Fixtures.Board();
                DataClient data = this.server.ClientCachingIn(this.cache.Path);
                var schematic = new SchematicViewModel(data, main, this.settings, board, Fixtures.BoardTitle, board.Schematics[0], new BoardTraces(data, board));
                _ = main.OpenAsync(schematic);
                AppTests.PageAfter<SchematicPage>(main);
                schematic.Select("U7");
                Dispatcher.UIThread.RunJobs();
                var touch = new Touch(window);

                AppTests.TapRow(touch, main, "6510 datasheet");
                UiTest.WaitFor(() => opener.Files.Count == 1);
                (string path, string title) = opener.Files[0];
                Assert.Equal("6510 datasheet", title);
                Assert.Equal(Fixtures.ImageBytes, File.ReadAllBytes(path));

                AppTests.TapRow(touch, main, "6510 on Wikipedia");
                Assert.Equal("https://en.wikipedia.org/wiki/MOS_Technology_6510", Assert.Single(opener.Links).AbsoluteUri);
            }
            finally
            {
                PlatformOpener.Current = null;
                window.Close();
            }
        });
    }

    // Turned sideways the schematic has no back arrow: a finger drawn right from the screen's left
    // edge goes back, as on every other page - further in, it moves the picture; upright, where
    // the back arrow is, the picture keeps a finger at the edge too.
    [Fact]
    public void Sideways_a_swipe_from_the_left_edge_leaves_the_schematic()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);
                AppTests.TapRow(touch, main, "Commodore 64");
                AppTests.PageAfter<BoardListPage>(main);
                AppTests.TapRow(touch, main, "250407 (long board)");
                AppTests.PageAfter<BoardPage>(main);
                AppTests.TapRow(touch, main, "Schematics 1 of 2");
                SchematicPage page = AppTests.PageAfter<SchematicPage>(main);

                AppTests.SwipeRight(touch, main, from: 10, at: 400);
                Assert.Same(page, main.CurrentPage);

                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                Assert.False(NavigationPage.GetHasNavigationBar(page));

                AppTests.SwipeRight(touch, main, from: 40, at: 200);
                Assert.Same(page, main.CurrentPage);

                AppTests.SwipeRight(touch, main, from: 10, at: 200);
                AppTests.PageAfter<BoardPage>(main);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // In the desktop preview, sideways - no bar, and a mouse cannot swipe back - Escape goes back,
    // and on the first page it does nothing (code review, 2026-12-15).
    [Fact]
    public void In_the_desktop_preview_Escape_goes_back_from_a_schematic_shown_sideways()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            App.GoBackOnEscape(window, main);

            try
            {
                var touch = new Touch(window);
                AppTests.TapRow(touch, main, "Commodore 64");
                AppTests.PageAfter<BoardListPage>(main);
                AppTests.TapRow(touch, main, "250407 (long board)");
                AppTests.PageAfter<BoardPage>(main);
                AppTests.TapRow(touch, main, "Schematics 1 of 2");
                SchematicPage page = AppTests.PageAfter<SchematicPage>(main);
                (window.Width, window.Height) = (800, 400);
                Dispatcher.UIThread.RunJobs();
                Assert.False(NavigationPage.GetHasNavigationBar(page));

                foreach (Type back in (Type[])[typeof(BoardPage), typeof(BoardListPage), typeof(HardwareListPage), typeof(HardwareListPage)])
                {
                    window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
                    UiTest.Pass(TimeSpan.FromMilliseconds(500));
                    Assert.IsType(back, main.CurrentPage);
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Escape with a question open is its Cancel - the page under it stays, and nothing is
    // deleted - and in the feedback's text box it leaves nothing (code review, 2026-12-15).
    [Fact]
    public void In_the_desktop_preview_Escape_cancels_a_question_and_stays_in_a_text_box()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();
            App.GoBackOnEscape(window, main);

            try
            {
                var touch = new Touch(window);
                UiTest.WaitFor(() => ((HardwareListViewModel)AppTests.ModelOf(main)).Hardware.Count > 0);
                touch.Tap(main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "SettingsRow"));
                var settings = (SettingsViewModel)AppTests.PageAfter<SettingsPage>(main).DataContext!;
                UiTest.WaitFor(() => settings.DeleteDataCommand.CanExecute(null));
                string held = settings.SavedData!;

                AppTests.TapRow(touch, main, "Delete downloaded data");
                UiTest.WaitFor(() => OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>().Any());

                window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
                UiTest.WaitFor(() => !OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>().Any());
                Assert.IsType<SettingsPage>(main.CurrentPage);
                Assert.Equal(held, settings.SavedData);

                // With no question open, Escape goes back - to the first page, which has the feedback.
                window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
                AppTests.PageAfter<HardwareListPage>(main);

                AppTests.TapRow(touch, main, "Send feedback");
                FeedbackPage feedback = AppTests.PageAfter<FeedbackPage>(main);
                TextBox box = feedback.FindControl<TextBox>("FeedbackBox")!;
                box.Focus();
                Dispatcher.UIThread.RunJobs();

                window.KeyPress(Key.Escape, RawInputModifiers.None, PhysicalKey.Escape, null);
                UiTest.Pass(TimeSpan.FromMilliseconds(500));
                Assert.Same(feedback, main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // *** OPENED AGAIN, THE APP WAS AN EMPTY SCREEN (seen in the Android emulator, 2026-12-29). ***
    // Android may throw an app's screen away to make room while the app itself runs on (the back button
    // did it too, until 2026-12-30), and makes a new one when it is opened again. The app is put on it
    // as it was left: the page it was on, which can be tapped, and back out the same way.
    [Fact]
    public void Put_on_a_new_screen_the_app_is_as_it_was_left()
    {
        UiTest.Run(() =>
        {
            MainView main = this.NewApp();
            Func<Control> screens = App.ScreensOf(main);
            Window first = AppTests.Show(screens());
            Window? second = null;

            try
            {
                AppTests.TapRow(new Touch(first), main, "Commodore 64");
                BoardListPage boards = AppTests.PageAfter<BoardListPage>(main);

                // As Avalonia's activity leaves the old screen, and fills the new one.
                first.Content = null;
                first.Close();
                Dispatcher.UIThread.RunJobs();
                second = AppTests.Show(screens());

                Assert.Same(boards, main.CurrentPage);
                Assert.Same(second, TopLevel.GetTopLevel(boards));
                Assert.True(boards.Bounds is { Width: > 300, Height: > 500 }, $"The page is {boards.Bounds}.");

                var touch = new Touch(second);
                AppTests.TapRow(touch, main, "250407 (long board)");
                AppTests.PageAfter<BoardPage>(main);
                touch.Tap(AppTests.BackArrow(main));
                Assert.Same(boards, AppTests.PageAfter<BoardListPage>(main));
            }
            finally
            {
                first.Close();
                second?.Close();
            }
        });
    }

    // *** ON ANDROID 10 AND 11 THE APP OPENED AGAIN SHOWED THE LIST AS IT WAS LEFT, DAYS OLD (code
    // review, 2026-12-29). *** Avalonia does not say that a new screen has come, so the list was not
    // asked for: it is, as when the app comes back to the screen it had - but not on the first.
    [Fact]
    public void Put_on_a_new_screen_the_hardware_list_is_asked_for_again()
    {
        UiTest.Run(() =>
        {
            MainView main = this.NewApp();
            Func<Control> screens = App.ScreensOf(main);
            Window first = AppTests.Show(screens());
            Window? second = null;

            try
            {
                var list = (HardwareListViewModel)AppTests.PageAfter<HardwareListPage>(main).DataContext!;
                UiTest.WaitFor(() => list.Hardware.Count == 2);
                Assert.Equal(1, AsksForTheList());
                this.server.Put(DataTree.MainFilePath, Fixtures.MainJsonWithVic20());

                first.Content = null;
                first.Close();
                Dispatcher.UIThread.RunJobs();
                second = AppTests.Show(screens());

                UiTest.WaitFor(() => list.Hardware.Count == 3);
                Assert.Equal(2, AsksForTheList());
            }
            finally
            {
                first.Close();
                second?.Close();
            }
        });

        int AsksForTheList()
        {
            lock (this.server.Requests)
                return this.server.Requests.Count(request => request.Path == DataTree.AddressOf(FakeServer.Root, DataTree.MainFilePath).AbsolutePath);
        }
    }

    // *** A QUESTION OPEN AS ANDROID THREW THE SCREEN AWAY COULD NEVER BE ANSWERED (code review,
    // 2026-12-29) *** - it lay on that screen - and "Delete downloaded data" stayed disabled until the
    // app was started again. It is answered Cancel: nothing is deleted, and the row asks again.
    [Fact]
    public void A_question_open_as_the_screen_goes_is_cancelled()
    {
        UiTest.Run(() =>
        {
            MainView main = this.NewApp();
            Func<Control> screens = App.ScreensOf(main);
            Window first = AppTests.Show(screens());
            Window? second = null;

            try
            {
                UiTest.WaitFor(() => ((HardwareListViewModel)AppTests.ModelOf(main)).Hardware.Count > 0);
                new Touch(first).Tap(main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "SettingsRow"));
                var settings = (SettingsViewModel)AppTests.PageAfter<SettingsPage>(main).DataContext!;
                UiTest.WaitFor(() => settings.DeleteDataCommand.CanExecute(null));
                AppTests.TapRow(new Touch(first), main, "Delete downloaded data");
                UiTest.WaitFor(() => main.OpenQuestion is not null);
                Assert.False(settings.DeleteDataCommand.CanExecute(null));

                // A file of the test's own, as the new screen asks for the list again: counted while that
                // was being saved, under a name of its own first, there was one file more (2026-12-29).
                string saved = Path.Combine(this.cache.Path, "saved");
                File.WriteAllText(saved, "saved");

                first.Content = null;
                first.Close();
                Dispatcher.UIThread.RunJobs();
                second = AppTests.Show(screens());

                UiTest.WaitFor(() => settings.DeleteDataCommand.CanExecute(null));
                Assert.True(File.Exists(saved), "The downloaded data was deleted.");
                Assert.Null(main.OpenQuestion);

                AppTests.TapRow(new Touch(second), main, "Delete downloaded data");
                UiTest.WaitFor(() => main.OpenQuestion is not null);
            }
            finally
            {
                first.Close();
                second?.Close();
            }
        });
    }

    // Android's back button, as Avalonia hands it to the app's pages (PageNavigationHost). *** WITH A
    // QUESTION OPEN IT WENT BACK A PAGE UNDER IT (seen in the emulator, 2026-12-29) *** and left the
    // question standing: it is the question's Cancel, and only then the way back - on the first page
    // it is left to the phone, which closes the app.
    [Fact]
    public void Androids_back_button_cancels_a_question_before_it_goes_back()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);
                UiTest.WaitFor(() => ((HardwareListViewModel)AppTests.ModelOf(main)).Hardware.Count > 0);
                touch.Tap(main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "SettingsRow"));
                var settings = (SettingsViewModel)AppTests.PageAfter<SettingsPage>(main).DataContext!;
                UiTest.WaitFor(() => settings.DeleteDataCommand.CanExecute(null));
                string held = settings.SavedData!;

                AppTests.TapRow(touch, main, "Delete downloaded data");
                UiTest.WaitFor(() => OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>().Any());

                Assert.True(PhonesBack());
                UiTest.WaitFor(() => !OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>().Any());
                Assert.IsType<SettingsPage>(main.CurrentPage);
                Assert.Equal(held, settings.SavedData);

                Assert.True(PhonesBack());
                AppTests.PageAfter<HardwareListPage>(main);
                Assert.False(PhonesBack());
            }
            finally
            {
                window.Close();
            }

            bool PhonesBack()
            {
                var pressed = new RoutedEventArgs(Page.PageNavigationSystemBackButtonPressedEvent);
                main.RaiseEvent(pressed);
                return pressed.Handled;
            }
        });
    }

    // A finger drawn 300 points right in 2-point steps, as a hand does, and lifted.
    private static void SwipeRight(Touch touch, MainView main, double from, double at)
    {
        var finger = touch.Press(main, new Point(from, at));

        for (double x = from + 2; x <= from + 300; x += 2)
        {
            touch.Move(main, finger, new Point(x, at));
            Dispatcher.UIThread.RunJobs();
        }

        touch.Release(main, finger, new Point(from + 300, at));
        UiTest.Pass(TimeSpan.FromMilliseconds(500));
    }

    // The app as it starts, its first page pushed, in a phone-sized window - without the pages'
    // slide, which headless time never finishes, unless asked for.
    private (Window Window, MainView Main) Start(bool slides = false)
    {
        MainView main = this.NewApp(slides);
        return (AppTests.Show(main), main);
    }

    private MainView NewApp(bool slides = false)
    {
        var main = new MainView(this.server.ClientCachingIn(this.cache.Path), this.settings, new FeedbackServer().Sender(), UsageServer.Off(this.settings));

        if (!slides)
            (main.PageTransition, main.ModalTransition) = (null, null);

        return main;
    }

    private static Window Show(Control app)
    {
        var window = new Window { Width = 400, Height = 800, Content = app };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return window;
    }

    // The page on top, once it is this one: a tap's page can come a moment after the tap - the
    // hardware list reads the boards' saved dates before it opens their list.
    private static T PageAfter<T>(MainView main)
        where T : Page
    {
        UiTest.WaitFor(() => main.CurrentPage is T);
        return (T)main.CurrentPage!;
    }

    private static PageViewModel ModelOf(MainView main) => (PageViewModel)main.CurrentPage!.DataContext!;

    private static Button BackArrow(MainView main) =>
        main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton");

    // The row on the page on top saying this - once its data has come - scrolled to and tapped.
    private static void TapRow(Touch touch, MainView main, string text)
    {
        Button? found = null;
        UiTest.WaitFor(() => (found = AppTests.Row(main.CurrentPage!, text)) is not null);
        Button row = found!;
        row.BringIntoView();
        Dispatcher.UIThread.RunJobs();
        touch.Tap(row);
    }

    // A button on the page holding this text, or none.
    private static Button? Row(Page page, string text) =>
        page.GetVisualDescendants().OfType<Button>()
            .FirstOrDefault(button => button.GetVisualDescendants().OfType<TextBlock>().Any(block => block.Text == text));

    private static bool ShownText(Page page, string text) =>
        page.GetVisualDescendants().OfType<TextBlock>().Any(block => block.Text == text && block.IsEffectivelyVisible);

    // Writes down what the app hands the phone to open.
    private sealed class RecordingOpener : IPlatformOpener
    {
        public List<(string Path, string Title)> Files { get; } = [];

        public List<Uri> Links { get; } = [];

        public Task<bool> OpenFileAsync(string path, string title)
        {
            this.Files.Add((path, title));
            return Task.FromResult(true);
        }

        public Task<bool> OpenLinkAsync(Uri link)
        {
            this.Links.Add(link);
            return Task.FromResult(true);
        }
    }
}
