using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Controls.Presenters;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

public sealed class AboutPageTests
{
    // The name beside the icon, not under it (owner request, 2026-12-11: "it has the icon shown
    // first and the "Classic Repair Toolbox" shown on next line - does not look good").
    [Fact]
    public void The_apps_name_is_beside_its_icon()
    {
        UiTest.Run(() =>
        {
            var page = new AboutPage { DataContext = new AboutViewModel(new RecordingNavigator()) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                Rect icon = AboutPageTests.BoundsIn(page.FindControl<Image>("AppIcon")!, page);
                Rect name = AboutPageTests.BoundsIn(page.FindControl<TextBlock>("AppName")!, page);

                Assert.True(name.Left >= icon.Right, $"The name starts at {name.Left}, the icon ends at {icon.Right}.");
                Assert.True(name.Top < icon.Bottom && name.Bottom > icon.Top, $"The name is at {name.Top}-{name.Bottom}, the icon at {icon.Top}-{icon.Bottom}.");
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Folded away until its row is tapped, and folded again by another tap (owner request,
    // 2026-12-11: "collapse the "Privacy" panel per default").
    [Fact]
    public void Privacy_opens_and_folds_when_its_row_is_tapped()
    {
        UiTest.Run(() =>
        {
            var page = new AboutPage { DataContext = new AboutViewModel(new RecordingNavigator()) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                var touch = new Touch(window);
                Button row = page.FindControl<Button>("PrivacyRow")!;
                TextBlock text = page.FindControl<TextBlock>("PrivacyText")!;
                Button policy = page.FindControl<Button>("PrivacyPolicyRow")!;
                Assert.True(row.IsEffectivelyVisible);
                Assert.False(text.IsEffectivelyVisible);
                Assert.False(policy.IsEffectivelyVisible);

                touch.Tap(row);
                Assert.True(text.IsEffectivelyVisible);
                Assert.True(policy.IsEffectivelyVisible);

                // Not a second tap of a double tap.
                Dispatcher.UIThread.RunJobs();
                touch.Tap(row);
                Assert.False(text.IsEffectivelyVisible);
                Assert.False(policy.IsEffectivelyVisible);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The changelog under the page, as the desktop's About tab shows its own: "Version " and the
    // number bold, and the items under it.
    [Fact]
    public void The_changelog_is_shown_with_its_versions_and_items()
    {
        UiTest.Run(() =>
        {
            var page = new AboutPage { DataContext = new AboutViewModel(new RecordingNavigator()) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                List<TextBlock> texts = page.FindControl<ItemsControl>("ChangelogList")!
                    .GetVisualDescendants().OfType<TextBlock>().Where(text => text.Inlines?.Count > 0).ToList();

                TextBlock heading = texts.First();
                // the date is the newest version's release day, moved to the day of the last change (.claude/hooks/changelog-date.js)
                Assert.Matches(@"^Version 1\.1\.0, \d{4}-[A-Z][a-z]+-\d{1,2}$", string.Concat(heading.Inlines!.OfType<Run>().Select(run => run.Text)));
                Assert.Equal(FontWeight.Bold, heading.Inlines!.OfType<Run>().Single(run => run.Text == "1.1.0").FontWeight);
                Assert.Contains(texts, text => text.Inlines!.OfType<Run>().Any(run => run.Text == "First public version"));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // An Android build made before the first version of its own has no changelog, and no heading over
    // nothing.
    [Fact]
    public void The_changelogs_heading_is_there_only_over_a_changelog()
    {
        UiTest.Run(() =>
        {
            foreach (DeviceWords words in new[] { DeviceWords.Apple, DeviceWords.Android })
            {
                var model = new AboutViewModel(new RecordingNavigator(), words);
                var page = new AboutPage { DataContext = model };
                Window window = UiTest.ShowInPages(page);

                try
                {
                    TextBlock heading = page.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Text == "Changelog");
                    Assert.Equal(model.Changelog.Count > 0, heading.IsVisible);
                }
                finally
                {
                    window.Close();
                }
            }
        });
    }

    // *** ONLY A LINE'S WORDS TOOK A TAP (found 2026-12-14). *** Avalonia finds only what is drawn
    // under a finger, and a line had nothing drawn beside its words: a finger just past a short
    // link opened nothing. The whole line opens its link, as a finger is too broad for the link's
    // words alone, and a tap on a line without one opens nothing.
    [Fact]
    public void A_tap_beside_a_changelog_lines_link_opens_it_and_on_another_line_nothing()
    {
        UiTest.Run(() =>
        {
            var navigator = new RecordingNavigator();
            (_, Window window, ItemsControl changelog) = AboutPageTests.ShowWithChangelog(navigator, """
                # 1.1.0, 2027-January-15
                -------------------------
                - **Application**
                  - [Video guide](https://youtu.be/abc)
                  - Fixed what was wrong
                """);

            try
            {
                int taps = 0;
                changelog.AddHandler(InputElement.TappedEvent, (_, _) => taps++, handledEventsToo: true);
                var touch = new Touch(window);

                // At opposite ends of their lines: a touch within 25 pt and half a second of the
                // last is a double tap's second, which is no tap.
                AboutPageTests.TapLine(touch, AboutPageTests.ContainerAt(changelog, 3), pastTheWords: false);
                Assert.Empty(navigator.Links);

                AboutPageTests.TapLine(touch, AboutPageTests.ContainerAt(changelog, 2), pastTheWords: true);
                Assert.Equal("https://youtu.be/abc", Assert.Single(navigator.Links).AbsoluteUri);
                Assert.Equal(2, taps);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // What the desktop CRT's changelog is written with - its "Application" heading and the two
    // levels under it, which this app's own has no more, code and a link - drawn as the desktop
    // draws it: a list a step further in each level, with a bullet of its own; code in a monospace
    // font on its ground; a link underlined in the link colour; an alert's title and bar in its
    // colour - each colour the theme's.
    [Fact]
    public void A_changelog_is_drawn_as_the_desktop_draws_it_in_either_theme()
    {
        UiTest.Run(() =>
        {
            (AboutPage page, Window window, ItemsControl changelog) = AboutPageTests.ShowWithChangelog(new RecordingNavigator(), """
                # 1.1.0, 2027-January-15
                -------------------------
                - **Application**
                  - Fixed `U7` showing [the wrong pinout](https://github.com/HovKlan-DH/CRT-iPhone/issues/1)
                    - Details go one level further in

                > [!CAUTION]
                > Something every user must know before updating.
                """);

            try
            {
                // The lines: the version, three items, the alert.
                List<TextBlock> bullets = [.. Enumerable.Range(1, 3).Select(i => AboutPageTests.LineAt(changelog, i).GetVisualDescendants().OfType<TextBlock>().First())];
                Assert.Equal(["•", "◦", "▪"], bullets.Select(bullet => bullet.Text));
                List<double> lefts = [.. bullets.Select(bullet => bullet.TranslatePoint(default, changelog)!.Value.X)];
                Assert.True(lefts[0] < lefts[1] && lefts[1] < lefts[2], $"The bullets are at {string.Join(", ", lefts)}.");

                List<Run> runs = AboutPageTests.RunsOf(AboutPageTests.LineAt(changelog, 2));
                Run code = runs.Single(run => run.Text == "U7");
                Run link = runs.Single(run => run.Text == "the wrong pinout");
                Assert.Contains("monospace", code.FontFamily.ToString(), StringComparison.Ordinal);
                Assert.Equal(TextDecorations.Underline, link.TextDecorations);

                var alert = Assert.IsType<Border>(AboutPageTests.LineAt(changelog, 4));
                TextBlock title = alert.GetVisualDescendants().OfType<TextBlock>().First();
                Assert.Equal("Caution", title.Text);
                Assert.Equal("Something every user must know before updating.", alert.GetVisualDescendants().OfType<TextBlock>().Last().Inlines!.Text);

                var linkColours = new List<IBrush?>();

                foreach (ThemeVariant theme in new[] { ThemeVariant.Light, ThemeVariant.Dark })
                {
                    window.RequestedThemeVariant = theme;
                    Dispatcher.UIThread.RunJobs();

                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.CodeBackgroundKey), code.Background);
                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.LinkKey), link.Foreground);
                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.AlertKey("Caution")), title.Foreground);
                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.AlertKey("Caution")), alert.BorderBrush);
                    linkColours.Add(link.Foreground);
                }

                Assert.NotSame(linkColours[0], linkColours[1]);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The rest of what a changelog can hold, drawn as the desktop draws it: a heading that is not a
    // version all bold over its line, plain words as they are, and a quote that is not an alert
    // without a title, its bar and words muted - each colour the theme's.
    [Fact]
    public void A_heading_plain_words_and_a_plain_quote_are_drawn_as_the_desktop_draws_them_in_either_theme()
    {
        UiTest.Run(() =>
        {
            (AboutPage page, Window window, ItemsControl changelog) = AboutPageTests.ShowWithChangelog(new RecordingNavigator(), """
                # 1.1.0, 2027-January-15
                -------------------------
                ## For maintainers
                Plain words under it.

                > A plain quote, not an alert.
                """);

            try
            {
                // The lines: the version, the heading, the words, the quote.
                Assert.Equal(4, changelog.ItemCount);
                TextBlock version = AboutPageTests.LineAt(changelog, 0).GetVisualDescendants().OfType<TextBlock>().Single();
                var heading = Assert.IsType<Border>(AboutPageTests.LineAt(changelog, 1));
                TextBlock headingText = Assert.IsType<TextBlock>(heading.Child);
                Assert.Equal("For maintainers", headingText.Inlines!.Text);
                Assert.Equal(16, headingText.FontSize);
                Assert.Equal(FontWeight.Bold, headingText.FontWeight);
                Assert.Equal(16, version.FontSize);
                Assert.Equal(FontWeight.Normal, version.FontWeight);
                Assert.Equal(new Thickness(0, 0, 0, 1), heading.BorderThickness);

                TextBlock words = Assert.IsType<TextBlock>(AboutPageTests.LineAt(changelog, 2));
                Assert.Equal("Plain words under it.", words.Inlines!.Text);
                Assert.Equal(FontWeight.Normal, words.FontWeight);
                Assert.Equal(new Thickness(0, 4, 0, 0), words.Margin);

                var quote = Assert.IsType<Border>(AboutPageTests.LineAt(changelog, 3));
                TextBlock quoted = Assert.Single(quote.GetVisualDescendants().OfType<TextBlock>());
                Assert.Equal("A plain quote, not an alert.", quoted.Inlines!.Text);

                var quoteColours = new List<IBrush?>();

                foreach (ThemeVariant theme in new[] { ThemeVariant.Light, ThemeVariant.Dark })
                {
                    window.RequestedThemeVariant = theme;
                    Dispatcher.UIThread.RunJobs();

                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.HeadingLineKey), heading.BorderBrush);
                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.QuoteBarKey), quote.BorderBrush);
                    Assert.Same(page.FindResource(theme, ChangelogLineTemplate.QuoteTextKey), quoted.Foreground);
                    Assert.Equal(AboutPageTests.Colour(page.FindResource(theme, "Fg") as IBrush), AboutPageTests.Colour(words.Foreground));
                    quoteColours.Add(quoted.Foreground);
                }

                Assert.NotSame(quoteColours[0], quoteColours[1]);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Folded away as Privacy is, and a licence's row, tapped, opens its text (owner request,
    // 2026-12-11).
    [Fact]
    public void Licences_open_when_their_row_is_tapped_and_a_licence_opens_its_text()
    {
        UiTest.Run(() =>
        {
            var navigator = new RecordingNavigator();
            var page = new AboutPage { DataContext = new AboutViewModel(navigator) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                var touch = new Touch(window);
                StackPanel panel = page.FindControl<StackPanel>("LicencesPanel")!;
                Assert.False(panel.IsEffectivelyVisible);

                touch.Tap(page.FindControl<Button>("LicencesRow")!);
                Assert.True(panel.IsEffectivelyVisible);

                Dispatcher.UIThread.RunJobs();
                Button own = page.FindControl<ItemsControl>("LicenceList")!.GetVisualDescendants().OfType<Button>().First();
                own.BringIntoView();
                Dispatcher.UIThread.RunJobs();
                touch.Tap(own);

                LicenceViewModel opened = Assert.IsType<LicenceViewModel>(Assert.Single(navigator.Pages));
                Assert.Equal("Classic Repair Toolbox for iPhone and iPad", opened.Title);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // SkiaSharp's notices are hundreds of paragraphs: only those on screen are drawn.
    [Fact]
    public void A_licences_text_draws_only_the_paragraphs_on_screen()
    {
        UiTest.Run(() =>
        {
            var licence = new LicenceViewModel(Licences.On(DeviceWords.Apple).Single(l => l.Name == "SkiaSharp and HarfBuzzSharp"));
            var page = new LicencePage { DataContext = licence };
            Window window = UiTest.ShowInPages(page);

            try
            {
                List<TextBlock> drawn = page.FindControl<ItemsControl>("ParagraphList")!.GetVisualDescendants().OfType<TextBlock>().ToList();

                Assert.True(licence.Paragraphs.Count > 300, $"{licence.Paragraphs.Count} paragraphs.");
                Assert.InRange(drawn.Count, 1, 60);
                Assert.Equal(licence.Paragraphs[0], drawn[0].Text);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Each link row - the desktop's About links, the privacy policy under the privacy note and the
    // source code under the licences' notice - says where it goes, and a finger anywhere on it, out
    // to the right end of the page's rows, opens it in the phone's browser. A fold's chevron points
    // down while the fold is open, and on again once it is folded.
    [Fact]
    public void Each_link_opens_from_a_tap_at_its_rows_right_end_and_a_folds_chevron_turns_while_open()
    {
        UiTest.Run(() =>
        {
            var navigator = new RecordingNavigator();
            var page = new AboutPage { DataContext = new AboutViewModel(navigator) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                var touch = new Touch(window);
                StackPanel content = AboutPageTests.Content(page);

                // At the right end of the page's rows, on the row's height - not of the row itself,
                // which a row only as wide as its words would move in with it.
                void TapRightEnd(Button row)
                {
                    window.UpdateLayout();
                    row.BringIntoView();
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();
                    var at = new Point(content.Bounds.Width - 4, row.TranslatePoint(default, content)!.Value.Y + (row.Bounds.Height / 2));
                    touch.Release(content, touch.Press(content, at), at);
                }

                List<Button> links = [.. page.GetVisualDescendants().OfType<Button>().Where(button => button.DataContext is LinkItem)];
                Assert.Equal(
                    [
                        "Project page on GitHub | github.com", "Fun-facts | classic-repair-toolbox.dk", "YouTube | www.youtube.com",
                        "Discord (accept the invite on the page) | discord.gg",
                    ],
                    links.Select(link => string.Join(" | ", AboutPageTests.Texts(link))));

                foreach (Button link in links)
                    TapRightEnd(link);

                Assert.Equal(
                    ["https://github.com/HovKlan-DH/Classic-Repair-Toolbox", "https://classic-repair-toolbox.dk/funfacts/", "https://www.youtube.com/@HovKlan-DH", "https://discord.gg/kVTtdvZtzE"],
                    navigator.Links.Select(link => link.ToString()));

                Button privacy = page.FindControl<Button>("PrivacyRow")!;
                Button licences = page.FindControl<Button>("LicencesRow")!;
                Assert.False(AboutPageTests.Turned(privacy));
                Assert.False(AboutPageTests.Turned(licences));

                TapRightEnd(privacy);
                Assert.True(AboutPageTests.Turned(privacy));
                Assert.False(AboutPageTests.Turned(licences));
                Button policy = page.FindControl<Button>("PrivacyPolicyRow")!;
                Assert.Equal(["Privacy policy", "classic-repair-toolbox.dk"], AboutPageTests.Texts(policy));
                TapRightEnd(policy);

                TapRightEnd(licences);
                Assert.True(AboutPageTests.Turned(licences));
                Button source = page.FindControl<Button>("SourceCodeRow")!;
                Assert.Equal(["Source code on GitHub", "github.com"], AboutPageTests.Texts(source));
                TapRightEnd(source);

                Assert.Equal(
                    ["https://classic-repair-toolbox.dk/privacy/", "https://github.com/HovKlan-DH/Classic-Repair-Toolbox/tree/main/mobile"],
                    navigator.Links.Skip(4).Select(link => link.ToString()));

                TapRightEnd(privacy);
                TapRightEnd(licences);
                Assert.False(AboutPageTests.Turned(privacy));
                Assert.False(AboutPageTests.Turned(licences));
                Assert.Empty(navigator.Pages);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The page in the desktop's colours, both folds open: the name's card in the card colour; the
    // version, where each link goes and each licence's kind in the muted text colour; every other
    // word in the text colour, the section headings too, as Settings'; and the chevrons at half
    // strength. (The
    // changelog's colours are A_changelog_is_drawn_as_the_desktop_draws_it_in_either_theme's.)
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_colours_are_the_desktops_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            var model = new AboutViewModel(new RecordingNavigator());
            var page = new AboutPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                model.TogglePrivacyCommand.Execute(null);
                model.ToggleLicencesCommand.Execute(null);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                Color Resource(string key) => Assert.IsAssignableFrom<ISolidColorBrush>(window.FindResource(variant, key)).Color;

                Assert.Equal(Resource("Bg"), AboutPageTests.Colour(page.Background));
                Assert.Equal(Resource("Card_Bg"), AboutPageTests.Colour(page.FindControl<Border>("HeaderCard")!.Background));

                HashSet<string> muted =
                [
                    model.Version, model.PrivacyPolicy.Where, model.SourceCode.Where,
                    .. model.Links.Select(link => link.Where), .. model.Licences.Select(licence => licence.Kind),
                ];

                ItemsControl changelog = page.FindControl<ItemsControl>("ChangelogList")!;
                List<TextBlock> texts =
                [
                    .. AboutPageTests.Content(page).GetVisualDescendants().OfType<TextBlock>()
                        .Where(text => text.IsEffectivelyVisible && !text.GetVisualAncestors().Contains(changelog)),
                ];

                foreach (string text in muted)
                    Assert.Contains(texts, block => block.Text == text);

                foreach (TextBlock text in texts)
                {
                    Color wanted = Resource(muted.Contains(text.Text!) ? "Text_Muted_Fg" : "Fg");
                    Assert.True(AboutPageTests.Colour(text.Foreground) == wanted, $"\"{text.Text}\" is in {AboutPageTests.Colour(text.Foreground)}, not {wanted}.");
                    Assert.True(text.Opacity == (text.Text == "›" ? 0.5 : 1), $"\"{text.Text}\" is at {text.Opacity}.");
                }

                Assert.Equal(2 + model.Licences.Count, texts.Count(text => text.Text == "›"));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The headings are Settings' (owner request, 2026-12-15: "make the About headings match
    // Settings"): its heading style, bold, and larger than a row's words.
    [Fact]
    public void Its_headings_are_settings_headings_bold_and_larger_than_the_rows_words()
    {
        UiTest.Run(() =>
        {
            var page = new AboutPage { DataContext = new AboutViewModel(new RecordingNavigator()) };
            Window window = UiTest.ShowInPages(page);

            try
            {
                List<TextBlock> texts = [.. AboutPageTests.Content(page).GetVisualDescendants().OfType<TextBlock>()];
                double rowSize = texts.Single(text => text.Text == "Privacy").FontSize;
                List<TextBlock> headings = [.. texts.Where(text => text.Classes.Contains("heading"))];

                Assert.Equal(["Links", "Changelog"], headings.Select(heading => heading.Text));
                Assert.DoesNotContain(texts, text => text.Classes.Contains("section"));

                foreach (TextBlock heading in headings)
                {
                    Assert.Equal(FontWeight.Bold, heading.FontWeight);
                    Assert.True(heading.FontSize > rowSize, $"\"{heading.Text}\" is {heading.FontSize} points, a row's words {rowSize}.");
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // With both folds open, every word on the page - the name on its card, the privacy note, the
    // licences' notice, each row - wraps within the page's margins, none drawn past the screen's
    // right edge. The test platform draws text wider than the phone does, so a word that fits here
    // fits there.
    [Fact]
    public void Every_text_wraps_within_the_pages_margins_with_both_folds_open()
    {
        UiTest.Run(() =>
        {
            var model = new AboutViewModel(new RecordingNavigator());
            var page = new AboutPage { DataContext = model };
            Window window = UiTest.ShowInPages(page);

            try
            {
                model.TogglePrivacyCommand.Execute(null);
                model.ToggleLicencesCommand.Execute(null);
                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                StackPanel content = AboutPageTests.Content(page);
                List<TextBlock> texts = [.. content.GetVisualDescendants().OfType<TextBlock>().Where(text => text.IsEffectivelyVisible)];
                Assert.True(texts.Count > 40, $"{texts.Count} texts.");

                foreach (TextBlock text in texts)
                {
                    // From its parent: an open fold's chevron is turned, and its own corner with it.
                    double left = ((Visual)text.GetVisualParent()!).TranslatePoint(new Point(text.Bounds.X, 0), content)!.Value.X;
                    double right = left + text.TextLayout.Width;
                    string words = text.Text ?? string.Concat(text.Inlines!.OfType<Run>().Select(run => run.Text));

                    Assert.True(
                        left >= -0.5 && right <= content.Bounds.Width + 0.5,
                        $"\"{words}\" is drawn from {left} to {right}, the page's words from 0 to {content.Bounds.Width}.");
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // What holds the page's words, inside its margins.
    private static StackPanel Content(AboutPage page) => page.GetVisualDescendants().OfType<StackPanel>().First();

    // What a row says, left to right.
    private static List<string?> Texts(Control row) => [.. row.GetVisualDescendants().OfType<TextBlock>().Select(text => text.Text)];

    // A fold's chevron turned a quarter round, pointing down, as an open fold's is drawn.
    private static bool Turned(Button row) =>
        row.GetVisualDescendants().OfType<TextBlock>().Single(text => text.Classes.Contains("chevron")).RenderTransform is { } turn
        && Math.Abs(turn.Value.M12 - 1) < 0.001;

    private static Color Colour(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;

    private static Rect BoundsIn(Control control, Visual page) =>
        new(control.TranslatePoint(default, page)!.Value, control.Bounds.Size);

    // The About page with this changelog in place of the app's own, which has no link, code or
    // alert yet - scrolled to it.
    private static (AboutPage Page, Window Window, ItemsControl Changelog) ShowWithChangelog(RecordingNavigator navigator, string markdown)
    {
        var page = new AboutPage { DataContext = new AboutViewModel(navigator) };
        Window window = UiTest.ShowInPages(page);
        ItemsControl changelog = page.FindControl<ItemsControl>("ChangelogList")!;
        changelog.ItemsSource = Changelog.Read(markdown);
        Dispatcher.UIThread.RunJobs();
        window.UpdateLayout();
        changelog.BringIntoView();
        Dispatcher.UIThread.RunJobs();
        return (page, window, changelog);
    }

    // What holds the changelog's line at this index, its spacing included.
    private static ContentPresenter ContainerAt(ItemsControl changelog, int index) =>
        (ContentPresenter)changelog.ContainerFromIndex(index)!;

    // What draws the changelog's line at this index.
    private static Control LineAt(ItemsControl changelog, int index) => AboutPageTests.ContainerAt(changelog, index).Child!;

    private static List<Run> RunsOf(Control line) =>
        [.. line.GetVisualDescendants().OfType<TextBlock>().Where(text => text.Inlines?.Count > 0).SelectMany(text => text.Inlines!.OfType<Run>())];

    // A finger on a line, scrolled into view first: at its left end, or at its right end, past a
    // short line's words.
    private static void TapLine(Touch touch, ContentPresenter line, bool pastTheWords)
    {
        line.BringIntoView();
        Dispatcher.UIThread.RunJobs();

        var at = new Point(pastTheWords ? line.Bounds.Width - 4 : 4, line.Bounds.Height / 2);

        if (pastTheWords)
        {
            TextBlock words = line.GetVisualDescendants().OfType<TextBlock>().Last(text => text.Inlines?.Count > 0);
            Assert.True(words.TranslatePoint(default, line)!.Value.X + words.DesiredSize.Width < at.X, "The line's words reach the finger.");
        }

        touch.Release(line, touch.Press(line, at), at);
    }
}
