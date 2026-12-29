using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Logic;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// ###########################################################################################
// A LICENCE'S TEXT AS ITS PAGE SHOWS IT (LicencePage), read to its end. The page draws only the
// paragraphs near the screen (VirtualizingStackPanel), guessing the height of the rest, so
// each licence the app ships is scrolled through as a finger scrolls it, a little at a time:
// wherever it stops, the paragraphs on the screen follow each other in order, none missing or
// drawn over another, none past the screen's right edge; every paragraph comes in turn; and the
// last ends on the screen, whole. That the first screen draws only a few is AboutPageTests'.
//
// A jump of most of a screen at a time once let the guessed heights pass a paragraph by
// between two stops (.NET's 356, 2026-12-14) - each stop showed its paragraphs in order, so no
// reader would meet it, and no finger moves that far in one frame.
// ###########################################################################################
public sealed class LicencePageTests
{
    // About what a quick flick moves the text in one frame.
    private const double Step = 60;

    public static TheoryData<string> Shipped
    {
        get
        {
            var names = new TheoryData<string>();

            foreach (Licence licence in LicencePageTests.OnEither)
                names.Add(licence.Name);

            return names;
        }
    }

    private static IEnumerable<Licence> OnEither => Licences.On(DeviceWords.Apple).Union(Licences.On(DeviceWords.Android));

    [Theory]
    [MemberData(nameof(LicencePageTests.Shipped))]
    public void A_licence_reads_to_its_end_each_paragraph_in_turn_and_within_the_screens_width(string name)
    {
        UiTest.Run(() =>
        {
            var licence = new LicenceViewModel(LicencePageTests.OnEither.Single(l => l.Name == name));
            var page = new LicencePage { DataContext = licence };
            Window window = UiTest.ShowInPages(page);

            try
            {
                ScrollViewer scroller = page.FindControl<ScrollViewer>("Scroller")!;
                ItemsControl list = page.FindControl<ItemsControl>("ParagraphList")!;
                var seen = new HashSet<int>();

                // Until the end, which the guessed heights may move as the paragraphs come.
                for (int stop = 0; ; stop++)
                {
                    Assert.True(stop < 20000, "The end was never reached.");
                    LicencePageTests.Look(list, scroller, licence.Paragraphs, seen);

                    if (scroller.Offset.Y + scroller.Viewport.Height >= scroller.Extent.Height - 0.5)
                        break;

                    scroller.Offset = new Vector(0, scroller.Offset.Y + LicencePageTests.Step);
                    Dispatcher.UIThread.RunJobs();
                    window.UpdateLayout();
                }

                Assert.Equal(Enumerable.Range(0, licence.Paragraphs.Count), seen.Order());

                // The last paragraph at the end, on the screen whole.
                var last = (Control)list.ContainerFromIndex(licence.Paragraphs.Count - 1)!;
                Rect onScreen = LicencePageTests.OnScreen(last, scroller);
                Assert.InRange(onScreen.Top, 0, scroller.Viewport.Height);
                Assert.InRange(onScreen.Bottom, onScreen.Top, scroller.Viewport.Height);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A finger drawn up the text moves it about as far as the finger went, the paragraphs it brings
    // drawn in turn; a flick glides on after the finger lifts, and stops at the end, the last
    // paragraph whole on the screen; and a finger drawn down from there brings the text back.
    [Fact]
    public void A_finger_scrolls_the_text_and_a_flick_glides_on_to_its_end_and_no_further()
    {
        UiTest.Run(() =>
        {
            var licence = new LicenceViewModel(Licences.On(DeviceWords.Apple).Single(l => l.Name == "Inter (the font)"));
            var page = new LicencePage { DataContext = licence };
            Window window = UiTest.ShowInPages(page);

            try
            {
                ScrollViewer scroller = page.FindControl<ScrollViewer>("Scroller")!;
                ItemsControl list = page.FindControl<ItemsControl>("ParagraphList")!;
                var touch = new Touch(window);
                var seen = new HashSet<int>();
                var middle = new Point(window.Bounds.Width / 2, 500);
                double End() => scroller.Extent.Height - scroller.Viewport.Height;

                Assert.True(End() > 1000, $"Inter's licence scrolls {End()}.");

                // Drawn up 300 and held still a moment before it lifts, so the text does not glide on.
                var finger = touch.Press(window, middle);

                for (int step = 1; step <= 150; step++)
                    touch.Move(window, finger, middle - new Vector(0, 2 * step));

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(window, finger, middle - new Vector(0, 300));
                UiTest.Pass(TimeSpan.FromMilliseconds(200));

                Assert.True(scroller.Offset.Y is >= 250 and <= 300, $"The text scrolled {scroller.Offset.Y} under a finger drawn up 300.");
                LicencePageTests.Look(list, scroller, licence.Paragraphs, seen);

                // Flicked up 150 and lifted while still moving: it glides on past where the finger
                // lifted, never past the end - until it is there.
                bool glided = false;

                for (int flick = 0; scroller.Offset.Y < End() - 0.5; flick++)
                {
                    Assert.True(flick < 20, $"After 20 flicks the text is at {scroller.Offset.Y} of {End()}.");
                    bool quick = LicencePageTests.Flick(touch, window, middle);
                    double lifted = scroller.Offset.Y;
                    UiTest.Pass(TimeSpan.FromMilliseconds(1000));
                    window.UpdateLayout();

                    glided |= scroller.Offset.Y > lifted + 1;
                    Assert.True(!quick || scroller.Offset.Y > lifted + 1 || scroller.Offset.Y >= End() - 0.5, $"Flick {flick} lifted at {lifted} and stopped there.");
                    Assert.True(scroller.Offset.Y <= End() + 0.5, $"The text is at {scroller.Offset.Y}, past its end at {End()}.");
                    LicencePageTests.Look(list, scroller, licence.Paragraphs, seen);
                }

                Assert.True(glided, "The text never glided on after the finger lifted.");

                var last = (Control)list.ContainerFromIndex(licence.Paragraphs.Count - 1)!;
                Rect onScreen = LicencePageTests.OnScreen(last, scroller);
                Assert.InRange(onScreen.Top, 0, scroller.Viewport.Height);
                Assert.InRange(onScreen.Bottom, onScreen.Top, scroller.Viewport.Height);

                // Drawn down 300, held: back up the text.
                double end = scroller.Offset.Y;
                finger = touch.Press(window, middle - new Vector(0, 200));

                for (int step = 1; step <= 150; step++)
                    touch.Move(window, finger, middle - new Vector(0, 200 - (2 * step)));

                UiTest.Pass(TimeSpan.FromMilliseconds(200));
                touch.Release(window, finger, middle + new Vector(0, 100));
                UiTest.Pass(TimeSpan.FromMilliseconds(200));

                Assert.True(end - scroller.Offset.Y is >= 250 and <= 300, $"The text came back {end - scroller.Offset.Y} under a finger drawn down 300.");
                LicencePageTests.Look(list, scroller, licence.Paragraphs, seen);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // A finger flicked up 150, its moves 10 ms apart - with no time between them its speed is left
    // to chance. False when the machine held it up on the way: Avalonia takes a finger that has not
    // moved for 40 ms as held still, and reads another speed from uneven moves, so such a flick may
    // stop where it lifts (2026-12-28). Waited for by the clock: a sleep of 10 ms can last 50.
    private static bool Flick(Touch touch, Window window, Point from)
    {
        var finger = touch.Press(window, from);
        var clock = System.Diagnostics.Stopwatch.StartNew();
        TimeSpan last = clock.Elapsed;
        bool quick = true;

        for (int step = 1; step <= 6; step++)
        {
            while (clock.Elapsed - last < TimeSpan.FromMilliseconds(10))
                Thread.SpinWait(100);

            TimeSpan sent = clock.Elapsed;

            if (step <= 5)
                touch.Move(window, finger, from - new Vector(0, 30 * step));
            else
                touch.Release(window, finger, from - new Vector(0, 150));

            quick &= clock.Elapsed - last < TimeSpan.FromMilliseconds(20);
            last = sent;
        }

        return quick;
    }

    // The text in the desktop's colours, 13 pt, each paragraph 16 pt in from either side of the
    // screen, the first 12 pt under the bar, and 10 pt between one paragraph and the next.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_paragraphs_sit_within_its_margins_in_the_desktops_colours_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            var licence = new LicenceViewModel(Licences.On(DeviceWords.Apple).Single(l => l.Name == "Classic Repair Toolbox for iPhone and iPad"));
            var page = new LicencePage { DataContext = licence };
            Window window = UiTest.ShowInPages(page);
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                window.UpdateLayout();
                ScrollViewer scroller = page.FindControl<ScrollViewer>("Scroller")!;
                ItemsControl list = page.FindControl<ItemsControl>("ParagraphList")!;

                Color Resource(string key) => Assert.IsAssignableFrom<ISolidColorBrush>(window.FindResource(variant, key)).Color;

                Assert.Equal(Resource("Bg"), LicencePageTests.Colour(page.Background));

                List<TextBlock> drawn =
                [
                    .. list.GetRealizedContainers().OrderBy(list.IndexFromContainer)
                        .Select(container => container.GetVisualDescendants().OfType<TextBlock>().Single()),
                ];

                Assert.True(drawn.Count >= 3, $"{drawn.Count} paragraphs drawn.");
                Assert.Equal(12, LicencePageTests.OnScreen(drawn[0], scroller).Top, tolerance: 0.5);
                Rect? above = null;

                foreach (TextBlock text in drawn)
                {
                    Rect at = LicencePageTests.OnScreen(text, scroller);
                    string paragraph = text.Text![..Math.Min(40, text.Text!.Length)];

                    Assert.True(LicencePageTests.Colour(text.Foreground) == Resource("Fg"), $"\"{paragraph}\" is in {LicencePageTests.Colour(text.Foreground)}.");
                    Assert.Equal(13, text.FontSize);
                    Assert.Equal(16, at.Left, tolerance: 0.5);
                    Assert.Equal(scroller.Viewport.Width - 16, at.Right, tolerance: 0.5);
                    Assert.True(text.TextLayout.Width <= at.Width + 0.5, $"\"{paragraph}\" is {text.TextLayout.Width} wide in its {at.Width}.");

                    if (above is { } before)
                        Assert.Equal(before.Bottom + 10, at.Top, tolerance: 0.5);

                    above = at;
                }
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The paragraphs drawn now, top to bottom: each its own text, right under the one before it,
    // its lines within the screen's width.
    private static void Look(ItemsControl list, ScrollViewer scroller, IReadOnlyList<string> paragraphs, HashSet<int> seen)
    {
        (Rect At, int Index)? above = null;

        foreach ((Control container, int index) in list.GetRealizedContainers()
                     .Select(container => (container, list.IndexFromContainer(container)))
                     .OrderBy(drawn => drawn.Item2))
        {
            TextBlock text = container.GetVisualDescendants().OfType<TextBlock>().Single();
            Rect at = LicencePageTests.OnScreen(container, scroller);
            double right = text.TranslatePoint(default, scroller)!.Value.X + text.TextLayout.Width;

            Assert.Equal(paragraphs[index], text.Text);
            Assert.True(right <= scroller.Viewport.Width + 0.5, $"Paragraph {index} ends at {right}, past the screen's {scroller.Viewport.Width}: \"{text.Text}\"");

            if (above is { } before)
            {
                Assert.Equal(before.Index + 1, index);
                Assert.Equal(before.At.Bottom, at.Top, tolerance: 0.5);
            }

            above = (at, index);
            seen.Add(index);
        }
    }

    private static Rect OnScreen(Control control, ScrollViewer scroller) =>
        new(control.TranslatePoint(default, scroller)!.Value, control.Bounds.Size);

    private static Color Colour(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;
}
