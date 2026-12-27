using System.Security.Cryptography;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Media;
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

// The image viewer: one of a component's pictures and baselines, what it shows on the bar under
// it, and the way to the one before and after. Its swipes on the bar are in MainViewTests, with
// the swipe-back MainView turns off for it.
public sealed class ImageViewerPageTests : IDisposable
{
    // Bytes of their own, so the picture under them is not the one the others share on the phone.
    private static readonly byte[] SlowBytes = [.. Fixtures.ImageBytes, 1];

    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // "Loading..." only for a step whose picture is a while coming, and then over the picture
    // shown before - which keeps its place, and still takes a finger through the notice. A step
    // to a picture already on the phone says nothing (each step once flickered a loading strip
    // over the page, 2026-12-11).
    [Fact]
    public void A_step_says_Loading_over_the_picture_only_while_its_picture_is_slow()
    {
        UiTest.Run(() =>
        {
            // The pinout of bytes of its own, then two baselines sharing theirs. Opened at the
            // last, which fetches nothing ahead, before the server holds the files back.
            BoardFile board = Fixtures.Board();
            board.Files.Add(new StoredFileRow { Name = "Component images/slow.png", Sha256 = Convert.ToHexStringLower(SHA256.HashData(ImageViewerPageTests.SlowBytes)) });
            this.server.Put(DataTree.StoredFilePath(board.Files[^1].Sha256, "x.png"), ImageViewerPageTests.SlowBytes);
            List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");
            images[0].File = "Component images/slow.png";
            (ImageViewerViewModel viewer, ImageViewerPage page, Window window) = this.Open(board, images, 2);

            try
            {
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Border notice = ImageViewerPageTests.Notice(page);
                UiTest.WaitFor(() => picture.Source is not null);
                this.server.FilesGate = new TaskCompletionSource();
                window.UpdateLayout();
                double top = picture.Bounds.Top;

                var shown = new List<bool>();
                notice.PropertyChanged += (_, e) =>
                {
                    if (e.Property == Visual.IsVisibleProperty)
                        shown.Add(e.GetNewValue<bool>());
                };

                // Back to pin 2, whose bytes the phone has: nothing said.
                object last = picture.Source!;
                var touch = new Touch(window);
                touch.Tap(ImageViewerPageTests.Button(page, "‹ Previous"));
                UiTest.WaitFor(() => picture.Source is not null && !ReferenceEquals(picture.Source, last));
                Assert.Equal("Pin 2 - A0", ImageViewerPageTests.Text(page, "Pin 2 - A0").Text);
                Assert.DoesNotContain(true, shown);

                // Back to the pinout, held on its way: the bar says the step at once, the notice a
                // moment later - a quick picture needs none - over pin 2's, still shown.
                object pin2 = picture.Source!;
                touch.Tap(ImageViewerPageTests.Button(page, "‹ Previous"));
                Assert.Equal("Pinout", ImageViewerPageTests.Text(page, "Pinout").Text);
                Assert.Equal("1 of 3", ImageViewerPageTests.Text(page, "1 of 3").Text);
                Assert.False(notice.IsVisible);

                UiTest.WaitFor(() => notice.IsVisible);
                window.UpdateLayout();
                Assert.True(notice.IsEffectivelyVisible);
                Assert.Same(pin2, picture.Source);
                Assert.Equal(top, picture.Bounds.Top);

                // Over the picture, at its top in the middle.
                Rect over = notice.Bounds;
                Assert.True(picture.Bounds.Contains(over), $"The notice at {over} is not over the picture at {picture.Bounds}.");
                Assert.Equal(picture.Bounds.Top + 8, over.Top, precision: 3);
                Assert.Equal(picture.Bounds.Center.X, over.Center.X, precision: 0);

                // A swipe begun on the notice is the picture's: on to pin 2 again, which comes.
                var from = new Point(over.Width / 2, over.Height / 2);
                var finger = touch.Press(notice, from);

                for (int step = 1; step <= 40; step++)
                    touch.Move(notice, finger, from - new Vector(2 * step, 0));

                touch.Release(notice, finger, from - new Vector(80, 0));
                Assert.Equal(1, viewer.Index);
                UiTest.WaitFor(() => !notice.IsVisible);
                Assert.Equal("Pin 2 - A0", ImageViewerPageTests.Text(page, "Pin 2 - A0").Text);
            }
            finally
            {
                this.server.FilesGate?.TrySetResult();
                window.Close();
                viewer.Dispose();
            }
        });
    }


    // The buttons are there for those who do not swipe: each steps, a finger that shakes a little
    // before it lifts still taps (only past 10 points sideways is it a swipe), and each is off at
    // its end, where a tap does nothing.
    [Fact]
    public void Previous_and_Next_step_and_each_is_off_at_its_end()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            (ImageViewerViewModel viewer, ImageViewerPage page, Window window) = this.Open(board, ComponentContent.ImagesOf(board, "U7", "PAL"), 0);

            try
            {
                Button previous = ImageViewerPageTests.Button(page, "‹ Previous");
                Button next = ImageViewerPageTests.Button(page, "Next ›");
                var touch = new Touch(window);
                Assert.False(previous.IsEffectivelyEnabled);
                Assert.True(next.IsEffectivelyEnabled);

                touch.Tap(previous);
                Assert.Equal(0, viewer.Index);

                // Down, 8 points sideways and 3 up in small steps, and up.
                var middle = new Point(next.Bounds.Width / 2, next.Bounds.Height / 2);
                var finger = touch.Press(next, middle);

                for (int step = 1; step <= 4; step++)
                    touch.Move(next, finger, middle + new Vector(-2 * step, -0.75 * step));

                touch.Release(next, finger, middle + new Vector(-8, -3));
                Assert.Equal(1, viewer.Index);
                Assert.Equal("2 of 3", ImageViewerPageTests.Text(page, "2 of 3").Text);
                Assert.True(previous.IsEffectivelyEnabled);

                touch.Tap(next);
                Assert.Equal(2, viewer.Index);
                Assert.False(next.IsEffectivelyEnabled);

                touch.Tap(next);
                Assert.Equal(2, viewer.Index);

                touch.Tap(previous);
                Assert.Equal(1, viewer.Index);
                Assert.True(next.IsEffectivelyEnabled);
            }
            finally
            {
                window.Close();
                viewer.Dispose();
            }
        });
    }

    // A note can be long. The bar under the picture grows no taller than its 200 points of notes,
    // so the picture keeps most of the screen, and a finger drawn up the notes scrolls them - it
    // goes to no other picture, and moves none.
    [Fact]
    public void Long_notes_scroll_on_the_bar_and_leave_the_picture_most_of_the_screen()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            List<ComponentImageRow> images = ComponentContent.ImagesOf(board, "U7", "PAL");
            images[0].Note = string.Join(' ', Enumerable.Range(1, 60).Select(n => $"Sentence {n} of the note says a little more about this picture."));
            (ImageViewerViewModel viewer, ImageViewerPage page, Window window) = this.Open(board, images, 0);

            try
            {
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                UiTest.WaitFor(() => picture.Source is not null);
                window.UpdateLayout();

                ScrollViewer notes = page.FindControl<Border>("InfoBar")!.GetVisualDescendants().OfType<ScrollViewer>().Single();
                Assert.Equal(200, notes.Bounds.Height);
                Assert.True(notes.Extent.Height > 600, $"The note is {notes.Extent.Height} points high.");
                Assert.True(picture.Bounds.Height > window.Height / 2, $"The picture has {picture.Bounds.Height} of the window's {window.Height} points.");

                double left = picture.OnScreen(default).X;
                SelectableTextBlock note = notes.GetVisualDescendants().OfType<SelectableTextBlock>().Single();
                var touch = new Touch(window);
                var from = new Point(note.Bounds.Width / 2, 150);
                var finger = touch.Press(notes, from);

                for (int step = 1; step <= 60; step++)
                    touch.Move(notes, finger, from - new Vector(0.5 * step % 2, 2 * step));

                Assert.True(notes.Offset.Y > 80, $"Drawn up 120 points, the notes scrolled {notes.Offset.Y}.");
                touch.Release(notes, finger, from - new Vector(0, 120));

                Assert.Equal(0, viewer.Index);
                Assert.Equal(left, picture.OnScreen(default).X, precision: 3);
                Assert.True(string.IsNullOrEmpty(note.SelectedText), $"Scrolling selected \"{note.SelectedText}\".");
            }
            finally
            {
                window.Close();
                viewer.Dispose();
            }
        });
    }

    // A finger resting on the bar - a thumb holding the phone - does not stop another from
    // swiping, and its own small moves neither take the swipe over nor end it.
    [Fact]
    public void A_finger_resting_on_the_bar_does_not_stop_another_from_swiping()
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            (ImageViewerViewModel viewer, ImageViewerPage page, Window window) = this.Open(board, ComponentContent.ImagesOf(board, "U7", "PAL"), 1);

            try
            {
                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Border bar = page.FindControl<Border>("InfoBar")!;
                UiTest.WaitFor(() => picture.Source is not null);
                window.UpdateLayout();
                double before = picture.OnScreen(default).X;

                var touch = new Touch(window);
                var rest = new Point(bar.Bounds.Width / 2, bar.Bounds.Height - 4);
                var thumb = touch.Press(bar, rest);
                var from = new Point(bar.Bounds.Width / 2, 20);
                var finger = touch.Press(bar, from);

                for (int step = 1; step <= 15; step++)
                {
                    touch.Move(bar, finger, from - new Vector(2 * step, 0));
                    touch.Move(bar, thumb, rest + new Vector(step % 2, 0));
                }

                Assert.Equal(before - 30, picture.OnScreen(default).X, precision: 3);

                for (int step = 16; step <= 40; step++)
                    touch.Move(bar, finger, from - new Vector(2 * step, 0));

                touch.Release(bar, finger, from - new Vector(80, 0));
                touch.Release(bar, thumb, rest);
                Assert.Equal(2, viewer.Index);
            }
            finally
            {
                window.Close();
                viewer.Dispose();
            }
        });
    }

    // The desktop's colours, as its component window shows a picture: its transparent parts on
    // their own colour, and the notice as the schematic's notices over a picture.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_colours_are_the_desktops_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            BoardFile board = Fixtures.Board();
            (ImageViewerViewModel viewer, ImageViewerPage page, Window window) = this.Open(board, ComponentContent.ImagesOf(board, "U7", "PAL"), 0);
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;
            Dispatcher.UIThread.RunJobs();

            try
            {
                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(variant, key));

                ZoomImage picture = page.FindControl<ZoomImage>("Picture")!;
                Border notice = ImageViewerPageTests.Notice(page);
                Assert.Equal(Resource("Bg"), picture.Background);
                Assert.Equal(Resource("ComponentPopup_ImageTransparent_Bg"), picture.PictureBackground);
                Assert.Equal(Resource("Panel_Border"), page.FindControl<Border>("InfoBar")!.BorderBrush);
                Assert.Equal(Resource("Schematics_TemporaryBar_Bg"), notice.Background);
                Assert.Equal(Resource("Schematics_TemporaryBar_Border"), notice.BorderBrush);
                Assert.Equal(Resource("Schematics_TemporaryBar_Fg"), notice.GetVisualDescendants().OfType<TextBlock>().Single().Foreground);
            }
            finally
            {
                window.Close();
                viewer.Dispose();
            }
        });
    }

    // Opened in the app, as a tap on a thumbnail opens it - MainView turns its swipe-back off
    // while this page is shown, or the swipe-back would take every finger moving sideways.
    private (ImageViewerViewModel Viewer, ImageViewerPage Page, Window Window) Open(BoardFile board, IReadOnlyList<ComponentImageRow> images, int start)
    {
        var settings = new PhoneSettings();
        DataClient data = this.server.ClientCachingIn(this.cache.Path);
        var main = new MainView(data, settings, new FeedbackServer().Sender(), UsageServer.Off(settings)) { PageTransition = null, ModalTransition = null };
        var window = new Window { Width = 400, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();

        var viewer = new ImageViewerViewModel(data, board, Fixtures.BoardTitle, "U7 | CPU | 6510", images, start);
        _ = main.OpenAsync(viewer);
        Dispatcher.UIThread.RunJobs();
        return (viewer, Assert.IsType<ImageViewerPage>(main.CurrentPage), window);
    }

    private static Border Notice(ImageViewerPage page) =>
        page.GetVisualDescendants().OfType<Border>().Single(border => border.Classes.Contains("overPicture"));

    private static Button Button(ImageViewerPage page, string content) =>
        page.GetVisualDescendants().OfType<Button>().Single(button => Equals(button.Content, content));

    private static TextBlock Text(ImageViewerPage page, string text) =>
        page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == text && block.IsEffectivelyVisible);
}
