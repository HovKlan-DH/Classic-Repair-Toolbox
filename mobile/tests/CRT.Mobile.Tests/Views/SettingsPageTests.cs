using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Controls.Presenters;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The Settings page as a finger meets it: what its own layout and styles promise. What a choice
// does to the app is in MainViewTests and SettingsViewModelTests.
public sealed class SettingsPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = new();
    private readonly RecordingNavigator navigator = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // A switch ends its row, as on an iPhone, and a finger at the row's right end turns it. The
    // theme makes a switch at least 154 points wide, its knob at the left of that: the knob sat in
    // the middle of the row, and a tap right of it did nothing (SettingsPage.axaml).
    [Theory]
    [InlineData("SoundSwitch")]
    [InlineData("VibrationSwitch")]
    [InlineData("WifiOnlySwitch")]
    [InlineData("UsageSwitch")]
    public void A_tap_at_the_right_end_of_a_switchs_row_turns_it(string name)
    {
        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();

            try
            {
                ToggleSwitch toggle = page.FindControl<ToggleSwitch>(name)!;
                var row = (Grid)toggle.Parent!;
                bool before = toggle.IsChecked == true;
                SettingsPageTests.ScrollTo(row);

                var touch = new Touch(window);
                var at = new Point(row.Bounds.Width - 4, row.Bounds.Height / 2);
                touch.Release(row, touch.Press(row, at), at);

                Assert.Equal(!before, toggle.IsChecked);
                Assert.Equal(1, this.navigator.SettingsApplied);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Delete downloaded data" as any row while there is something to delete; with nothing left,
    // its line still a row's, its words faded - their red too, which the theme's disabled colour
    // does not reach - and a tap on it asks nothing.
    [Fact]
    public void Delete_downloaded_data_fades_once_nothing_is_left_and_a_tap_then_asks_nothing()
    {
        File.WriteAllBytes(Path.Combine(this.cache.Path, "main.json"), new byte[2048]);

        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();

            try
            {
                Button row = page.FindControl<Button>("DeleteDataRow")!;
                TextBlock words = row.GetVisualDescendants().OfType<TextBlock>().Single();
                TextBlock saved = page.FindControl<TextBlock>("SavedDataText")!;
                UiTest.WaitFor(() => saved.Text is not null);
                Assert.NotEqual("0 bytes", saved.Text);
                Assert.True(row.IsEffectivelyEnabled);
                Assert.Equal(1, words.Opacity);

                SettingsPageTests.ScrollTo(row);
                var touch = new Touch(window);
                touch.Tap(row);
                Assert.Single(this.navigator.Questions);
                UiTest.WaitFor(() => saved.Text == "0 bytes");

                Assert.Empty(this.cache.AllFiles());
                Assert.False(row.IsEffectivelyEnabled);
                Assert.Equal(0.4, words.Opacity);
                ContentPresenter line = row.GetVisualDescendants().OfType<ContentPresenter>().First(presenter => presenter.Name == "PART_ContentPresenter");
                Assert.Equal(Colors.Transparent, Assert.IsAssignableFrom<ISolidColorBrush>(line.Background).Color);
                Assert.Same(page.FindResource(page.ActualThemeVariant, "Table_BorderRowLine"), line.BorderBrush);

                touch.Tap(row);
                Assert.Single(this.navigator.Questions);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // One row a theme, the chosen one alone ticked - "System" at first - and a tap on another
    // moves the tick there and puts the choice on the app.
    [Fact]
    public void The_chosen_theme_alone_is_ticked_and_a_tap_on_another_moves_the_tick()
    {
        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();

            try
            {
                List<Button> rows = SettingsPageTests.ThemeRows(page);
                Assert.Equal(["System", "Light", "Dark"], rows.Select(SettingsPageTests.NameOf));
                Assert.Equal(["System"], SettingsPageTests.Ticked(rows));

                var touch = new Touch(window);
                touch.Tap(rows[2]);
                Assert.Equal(["Dark"], SettingsPageTests.Ticked(rows));
                Assert.Equal(1, this.navigator.SettingsApplied);

                touch.Tap(rows[1]);
                Assert.Equal(["Light"], SettingsPageTests.Ticked(rows));
                Assert.Equal(2, this.navigator.SettingsApplied);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The page in the desktop's colours: its headings and the rows' words in the text colour, as
    // the desktop's Configuration tab heads its sections, what is said under a row in the muted
    // one, "Fun facts" in that text in the links' colour, the chosen theme's tick in the accent's,
    // and "Delete downloaded data" in the failure red.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_colours_are_the_desktops_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                TextBlock saved = page.FindControl<TextBlock>("SavedDataText")!;
                UiTest.WaitFor(() => saved.Text is not null);
                window.UpdateLayout();

                Color Resource(string key) => Assert.IsAssignableFrom<ISolidColorBrush>(window.FindResource(variant, key)).Color;
                Color ColourOf(string text) => SettingsPageTests.Colour(SettingsPageTests.Text(page, text).Foreground);

                Assert.Equal(Resource("Bg"), SettingsPageTests.Colour(page.Background));

                foreach (string heading in SettingsPageTests.Headings)
                    Assert.True(ColourOf(heading) == Resource("Fg"), $"The heading \"{heading}\" is in {ColourOf(heading)}.");

                foreach (string words in new[] { "System", "Light", "Dark", "Click sound", "Vibration", "Download over Wi-Fi only", "Downloaded data", "Send anonymous usage statistics" })
                    Assert.True(ColourOf(words) == Resource("Fg"), $"\"{words}\" is in {ColourOf(words)}.");

                foreach (TextBlock said in new[] { "UsageText", "SavedDataText" }.Select(name => page.FindControl<TextBlock>(name)!))
                    Assert.True(SettingsPageTests.Colour(said.Foreground) == Resource("Text_Muted_Fg"), $"\"{said.Name ?? said.Text}\" is in {SettingsPageTests.Colour(said.Foreground)}.");

                Run funFacts = SettingsPageTests.FunFacts(page);
                Assert.Equal(Resource("Link_Fg"), SettingsPageTests.Colour(funFacts.Foreground));
                Assert.Equal(TextDecorations.Underline, funFacts.TextDecorations);

                TextBlock tick = SettingsPageTests.ThemeRows(page)[0].GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "✓");
                Assert.Equal(Resource("AccentTextFillColorPrimaryBrush"), SettingsPageTests.Colour(tick.Foreground));
                Assert.Equal(Resource("Text_Fail_Fg"), ColourOf("Delete downloaded data"));

                foreach (TextBlock chevron in page.GetVisualDescendants().OfType<TextBlock>().Where(block => block.Text == "›"))
                {
                    Assert.Equal(Resource("Fg"), SettingsPageTests.Colour(chevron.Foreground));
                    Assert.Equal(0.5, chevron.Opacity);
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // "Fun facts" is a link in the text under the usage switch, as in the desktop's (owner request,
    // 2026-12-15): a tap on its words opens the page, and so does one a little below them, as a
    // finger lands; a tap on the text's other words opens nothing.
    [Fact]
    public void Fun_facts_in_the_usage_text_opens_its_page_and_the_texts_other_words_do_not()
    {
        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();

            try
            {
                TextBlock text = page.FindControl<TextBlock>("UsageText")!;
                SettingsPageTests.ScrollTo(text);
                window.UpdateLayout();
                List<Rect> link = SettingsPageTests.WordsIn(text, "Fun facts");
                var touch = new Touch(window);

                void TapAt(Point at) => touch.Release(text, touch.Press(text, at), at);

                foreach (string other in new[] { "anonymous", "maintainers", "motivation" })
                {
                    Point at = SettingsPageTests.WordsIn(text, other)[0].Center;
                    Assert.All(link, words => Assert.False(words.Inflate(12).Contains(at), $"\"{other}\" is next to the link, not away from it."));
                    TapAt(at);
                }

                Assert.Empty(this.navigator.Links);

                TapAt(link[0].Center);
                Assert.Equal([new Uri("https://classic-repair-toolbox.dk/funfacts/")], this.navigator.Links);

                // A tap elsewhere first: two taps this close in time and place are a double tap.
                TapAt(SettingsPageTests.WordsIn(text, "anonymous")[0].Center);
                TapAt(new Point(link[0].Center.X, link[0].Bottom + 4));
                Assert.Equal(2, this.navigator.Links.Count);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The headings stand out from the words under them (owner request, 2026-12-15: they looked
    // "a little too much like normal text in a sentence"): bold, and larger than a row's words.
    // The themes, the Wi-Fi switch and the storage rows have no text under them any more (owner
    // requests, 2026-12-15): what is said in the muted colour is the data's size and the usage
    // statistics' text alone.
    [Fact]
    public void The_headings_are_bold_and_larger_than_the_rows_words()
    {
        UiTest.Run(() =>
        {
            (SettingsPage page, Window window) = this.Show();

            try
            {
                double rowSize = SettingsPageTests.Text(page, "Click sound").FontSize;

                foreach (TextBlock heading in SettingsPageTests.Headings.Select(heading => SettingsPageTests.Text(page, heading)))
                {
                    Assert.Equal(FontWeight.Bold, heading.FontWeight);
                    Assert.True(heading.FontSize > rowSize, $"\"{heading.Text}\" is {heading.FontSize} points, a row's words {rowSize}.");
                }

                Assert.Equal(
                    SettingsPageTests.Headings,
                    page.GetVisualDescendants().OfType<TextBlock>().Where(block => block.Classes.Contains("heading")).Select(block => block.Text));
                Assert.Equal(
                    ["SavedDataText", "UsageText"],
                    page.GetVisualDescendants().OfType<TextBlock>().Where(block => block.Classes.Contains("rowDetail")).Select(block => block.Name));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The page as Settings opens: pushed in a phone-sized window, its data counted.
    private (SettingsPage Page, Window Window) Show()
    {
        var model = new SettingsViewModel(this.navigator, new PhoneSettings(), this.server.ClientCachingIn(this.cache.Path));
        var page = new SettingsPage { DataContext = model };
        Window window = UiTest.ShowInPages(page);
        _ = model.LoadCommand.ExecuteAsync(null);
        return (page, window);
    }

    // Scrolled to, as a finger would before tapping a row further down than the window shows.
    private static void ScrollTo(Control row)
    {
        row.BringIntoView();
        Dispatcher.UIThread.RunJobs();
    }

    // The theme rows, top to bottom.
    private static List<Button> ThemeRows(SettingsPage page) =>
        page.GetVisualDescendants().OfType<Button>().Where(button => button.DataContext is Choice).ToList();

    private static string? NameOf(Button row) => SettingsPageTests.Texts(row).First();

    // The themes whose rows show the tick.
    private static List<string?> Ticked(List<Button> rows) =>
        rows.Where(row => row.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == "✓").IsVisible)
            .Select(SettingsPageTests.NameOf)
            .ToList();

    // What a row says, left to right - the tick left out.
    private static List<string?> Texts(Control row) =>
        row.GetVisualDescendants().OfType<TextBlock>().Where(block => block.Text != "✓").Select(block => block.Text).ToList();

    private static TextBlock Text(SettingsPage page, string text) =>
        page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == text);

    // The page's headings, top to bottom.
    private static readonly string[] Headings = ["Theme", "When tapping a button or a schematic", "Data download", "Storage", "Usage statistics"];

    // The link in the text under the usage switch.
    private static Run FunFacts(SettingsPage page) =>
        page.FindControl<TextBlock>("UsageText")!.Inlines!.OfType<Run>().Single(run => run.Text == "Fun facts");

    // Where words in a text are drawn, a box a line they are on.
    private static List<Rect> WordsIn(TextBlock text, string words)
    {
        int start = string.Concat(text.Inlines!.OfType<Run>().Select(run => run.Text)).IndexOf(words, StringComparison.Ordinal);
        Assert.True(start >= 0, $"\"{words}\" is not in the text.");
        return text.TextLayout.HitTestTextRange(start, words.Length).ToList();
    }

    private static Color Colour(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;
}
