#if DEBUG
using System.Text.Json;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The developer's start shortcut (CRT_START, Debug builds only): the app started with it, as
// the simulator starts it, lands on the page it names - tapped through to it page by page, so
// the back arrow leads out the same way.
public sealed class StartShortcutTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // CRT_START's "zoom:" part: the times, and the point as fractions of the picture - read the same
    // whatever the phone's or the Mac's language writes a decimal point as.
    [Fact]
    public void A_zoom_part_reads_its_times_and_point()
    {
        Assert.Equal((3, null), StartShortcut.ZoomOf("zoom:3"));
        Assert.Equal((2.5, new Point(0.73, 0.4)), StartShortcut.ZoomOf("zoom:2.5@0.73,0.4"));
    }

    [Theory]
    [InlineData("U7")]
    [InlineData("zoom:")]
    [InlineData("zoom:0")]
    [InlineData("zoom:-2")]
    [InlineData("zoom:three")]
    [InlineData("zoom:2@0.5")]
    [InlineData("zoom:2@0.5,0.5@1")]
    [InlineData("zoom:NaN")]
    [InlineData("zoom:Infinity")]
    [InlineData("zoom:2@NaN,0.5")]
    [InlineData("zoom:2@0.5,-Infinity")]
    public void Anything_else_is_no_zoom(string part) => Assert.Null(StartShortcut.ZoomOf(part));

    // Each page the shortcut reaches, with the pages a person taps through to get there under it.
    [Theory]
    [InlineData("Commodore 64", "Commodore 64", "HardwareListPage BoardListPage")]
    [InlineData("Commodore/C64/250407", "250407 (long board)", "HardwareListPage BoardListPage BoardPage")]
    [InlineData("Commodore/C64/250407|Schematics 1 of 2", "Schematics 1 of 2", "HardwareListPage BoardListPage BoardPage SchematicPage")]
    [InlineData("Settings", "Settings", "HardwareListPage SettingsPage")]
    [InlineData("About", "About", "HardwareListPage AboutPage")]
    [InlineData("About|Licences|.NET", ".NET", "HardwareListPage AboutPage LicencePage")]
    public void A_start_lands_on_the_page_it_names_with_the_way_there_under_it(string start, string title, string pages)
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(start);

            try
            {
                string[] expected = pages.Split(' ');
                UiTest.WaitFor(() => main.CurrentPage?.GetType().Name == expected[^1]);

                Assert.Equal(expected, main.NavigationStack.Select(page => page.GetType().Name));
                Assert.Equal(title, ((PageViewModel)main.CurrentPage!.DataContext!).Title);
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // A component named is chosen, its panel open; a fourth part opens one of its pins'
    // baselines, or one of its pictures, on the picture viewer over the schematic.
    [Theory]
    [InlineData("2", "Pin 2")]
    [InlineData("Pinout", "Pinout")]
    public void A_component_named_is_chosen_and_a_fourth_part_opens_its_baseline_or_picture(string fourth, string heading)
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start($"Commodore/C64/250407|Board layout|U7|{fourth}");

            try
            {
                UiTest.WaitFor(() => main.CurrentPage is ImageViewerPage);
                var viewer = (ImageViewerViewModel)main.CurrentPage!.DataContext!;
                var schematic = (SchematicViewModel)main.NavigationStack[^2].DataContext!;

                Assert.Equal(
                    ["HardwareListPage", "BoardListPage", "BoardPage", "SchematicPage", "ImageViewerPage"],
                    main.NavigationStack.Select(page => page.GetType().Name));
                Assert.Equal("U7", schematic.Selected?.Label);
                Assert.Equal("U7 | CPU | 6510", viewer.Title);
                Assert.StartsWith(heading, viewer.Heading);
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // A fourth part naming one of its files hands it to the phone to show, downloaded first.
    [Fact]
    public void A_components_file_named_goes_to_the_phones_own_opener()
    {
        var opener = new RecordingOpener();

        UiTest.Run(() =>
        {
            PlatformOpener.Current = opener;
            (Window window, MainView main) = this.Start("Commodore/C64/250407|Board layout|U7|6510 datasheet");

            try
            {
                UiTest.WaitFor(() => opener.Files.Count == 1);

                Assert.Equal("6510 datasheet", opener.Files[0].Title);
                Assert.Equal(Fixtures.ImageBytes, File.ReadAllBytes(opener.Files[0].Path));
                Assert.Equal("U7", ((SchematicViewModel)main.CurrentPage!.DataContext!).Selected?.Label);
            }
            finally
            {
                PlatformOpener.Current = null;
                StartShortcutTests.Stop(window);
            }
        });
    }

    // "#pins": the chosen component's panel scrolled down to its pins' heading.
    [Fact]
    public void Pins_scrolls_the_components_panel_down_to_its_pins()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start("Commodore/C64/250407|Board layout|U7|#pins");

            try
            {
                ScrollViewer scroller = null!;
                StackPanel pins = null!;
                UiTest.WaitFor(() =>
                {
                    if (main.GetVisualDescendants().OfType<ComponentPanelView>().FirstOrDefault() is not { } panel)
                        return false;

                    scroller = panel.FindControl<ScrollViewer>("Scroller")!;
                    pins = panel.FindControl<StackPanel>("PinsSection")!;
                    return scroller.Offset.Y > 0;
                });

                Point top = pins.TranslatePoint(default, scroller)!.Value;
                Assert.Equal(0, top.Y, tolerance: 1);
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // "net:<name>" traces that KiCad net, as a tap on its copper would, and chooses no component.
    [Fact]
    public void A_net_named_is_traced_and_no_component_chosen()
    {
        BoardFile board = Fixtures.Board();
        board.Schematics[0].CadName = "board - PCB Top";
        KiCadFixtures.PutOn(this.server, board);
        this.server.Put(DataTree.BoardFilePath(Fixtures.BoardId), JsonSerializer.Serialize(board, DataJson.Default.BoardFile));

        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start("Commodore/C64/250407|Board layout|net:A0");

            try
            {
                UiTest.WaitFor(() => main.CurrentPage?.DataContext is SchematicViewModel { TracedText: not null });
                var schematic = (SchematicViewModel)main.CurrentPage!.DataContext!;

                Assert.Equal("A0", schematic.TracedText);
                Assert.Null(schematic.Selected);
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // "About|Privacy": About's privacy note unfolded - it opens below the phone's screen - and
    // scrolled into view.
    [Fact]
    public void About_Privacy_unfolds_the_privacy_note_into_view()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start("About|Privacy");

            try
            {
                UiTest.WaitFor(() => main.CurrentPage is AboutPage page && page.FindControl<TextBlock>("PrivacyText")!.IsEffectivelyVisible);
                TextBlock privacy = main.CurrentPage!.FindControl<TextBlock>("PrivacyText")!;
                UiTest.WaitFor(() => privacy.FindAncestorOfType<ScrollViewer>()!.Offset.Y > 0);

                ScrollViewer scroller = privacy.FindAncestorOfType<ScrollViewer>()!;
                Point top = privacy.TranslatePoint(default, scroller)!.Value;
                Assert.InRange(top.Y, 0, scroller.Viewport.Height - 1);
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // "Feedback": the feedback page from the first page, as its "Send feedback" opens it.
    [Fact]
    public void Feedback_opens_the_feedback_page_from_the_first_page()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start("Feedback");

            try
            {
                UiTest.WaitFor(() => main.CurrentPage is FeedbackPage);

                Assert.Equal(["HardwareListPage", "FeedbackPage"], main.NavigationStack.Select(page => page.GetType().Name));
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // "Settings|Delete": Settings' "Delete downloaded data" tapped, once the data is counted -
    // its popup asking first, nothing deleted.
    [Fact]
    public void Settings_Delete_asks_in_its_popup_and_deletes_nothing()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start("Settings|Delete");

            try
            {
                AlertPopup? alert = null;
                UiTest.WaitFor(() => (alert = OverlayLayer.GetOverlayLayer(main)?.Children.OfType<AlertPopup>().SingleOrDefault()) is not null);

                Assert.Contains("Delete downloaded data?", alert!.GetVisualDescendants().OfType<TextBlock>().Select(text => text.Text));
                Assert.IsType<SettingsPage>(main.CurrentPage);
                Assert.NotEmpty(this.cache.AllFiles());
            }
            finally
            {
                StartShortcutTests.Stop(window);
            }
        });
    }

    // The app as the simulator starts it with CRT_START set - without the pages' slide, which
    // headless time never finishes. The shortcut reads CRT_START once the first page is up; the
    // test's Stop clears it.
    private (Window Window, MainView Main) Start(string start)
    {
        Environment.SetEnvironmentVariable("CRT_START", start);
        var main = new MainView(this.server.ClientCachingIn(this.cache.Path), this.settings, new FeedbackServer().Sender(), UsageServer.Off(this.settings)) { PageTransition = null, ModalTransition = null };
        var window = new Window { Width = 400, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        return (window, main);
    }

    // CRT_START cleared first: every MainView a later test starts would follow it.
    private static void Stop(Window window)
    {
        Environment.SetEnvironmentVariable("CRT_START", null);
        window.Close();
    }

    // Writes down what the app hands the phone to open.
    private sealed class RecordingOpener : IPlatformOpener
    {
        public List<(string Path, string Title)> Files { get; } = [];

        public Task<bool> OpenFileAsync(string path, string title)
        {
            this.Files.Add((path, title));
            return Task.FromResult(true);
        }

        public Task<bool> OpenLinkAsync(Uri link) => Task.FromResult(true);
    }
}
#endif
