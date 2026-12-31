using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Presenters;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.Threading;
using Avalonia.VisualTree;
using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;
using CRT.Mobile.Views;

namespace CRT.Mobile.Tests.Views;

// The feedback page as a finger and the keyboard meet it, pushed as Settings' "Send feedback"
// pushes it: writing, sending, the thanks, and the back arrow out. What is sent and remembered is
// in FeedbackViewModelTests; the page opened from Settings under the bar, in MainViewTests.
public sealed class FeedbackPageTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly FeedbackServer feedback = new();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.feedback.Dispose();
        this.server.Dispose();
        this.cache.Dispose();
    }

    // Send is a button in the page, under what is written and at its right, as tall as a finger
    // needs - greyed until there is feedback, an address alone not enough. While it goes, the page
    // shows it going and what was written cannot be changed. Once sent, the page thanks, the form
    // and Send gone, and the back arrow leads out.
    [Fact]
    public void Feedback_written_and_sent_thanks_and_the_back_arrow_leads_out()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main, FeedbackPage page) = this.Open();

            try
            {
                Button send = page.FindControl<Button>("SendButton")!;
                TextBox email = page.FindControl<TextBox>("EmailBox")!;
                TextBox text = page.FindControl<TextBox>("FeedbackBox")!;
                ProgressBar going = page.GetVisualDescendants().OfType<ProgressBar>().Single();
                Rect textAt = FeedbackPageTests.At(text, window), sendAt = FeedbackPageTests.At(send, window);

                Assert.Equal("Send feedback", send.Content);
                Assert.True(sendAt.Top >= textAt.Bottom, $"Send ({sendAt}) is under the feedback ({textAt}).");
                Assert.Equal(textAt.Right, sendAt.Right, precision: 3);
                Assert.True(sendAt.Height >= 44, $"Send is {sendAt.Height} high.");

                var touch = new Touch(window);
                Assert.False(send.IsEffectivelyEnabled);
                Assert.False(going.IsEffectivelyVisible);

                FeedbackPageTests.Write(touch, window, email, "me@example.com");
                Assert.False(send.IsEffectivelyEnabled);
                FeedbackPageTests.Write(touch, window, text, "The board list is great.");
                Assert.True(send.IsEffectivelyEnabled);

                this.feedback.Gate = new TaskCompletionSource();
                touch.Tap(send);

                Assert.True(going.IsEffectivelyVisible);
                Assert.False(email.IsEffectivelyEnabled);
                Assert.False(text.IsEffectivelyEnabled);
                Assert.False(send.IsEffectivelyEnabled);
                Assert.True(FeedbackPageTests.Back(main).IsEffectivelyVisible);

                this.feedback.Gate.SetResult();
                TextBlock thanks = FeedbackPageTests.Text(page, "Thank you!");
                UiTest.WaitFor(() => thanks.IsEffectivelyVisible);

                var post = Assert.Single(this.feedback.Posts);
                Assert.Equal("me@example.com", post.Fields["email"]);
                Assert.Equal("The board list is great.", post.Fields["feedback"]);
                Assert.Equal("test phone", post.Fields["hardware"]);
                Assert.Equal("1.0", post.Fields["os"]);
                Assert.False(text.IsEffectivelyVisible);
                Assert.False(send.IsEffectivelyVisible);

                touch.Tap(FeedbackPageTests.Back(main));
                Assert.IsType<HardwareListPage>(main.CurrentPage);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The back arrow while it sends leaves the page and stops the send: on a stalled line the
    // feedback once could not be left for up to 30 seconds (2026-12-11).
    [Fact]
    public void Going_back_while_it_sends_stops_the_send()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main, FeedbackPage page) = this.Open();

            try
            {
                var touch = new Touch(window);
                FeedbackPageTests.Write(touch, window, page.FindControl<TextBox>("FeedbackBox")!, "Hello");

                this.feedback.Gate = new TaskCompletionSource();
                touch.Tap(page.FindControl<Button>("SendButton")!);
                var model = (FeedbackViewModel)page.DataContext!;
                Assert.True(model.IsSending);

                touch.Tap(FeedbackPageTests.Back(main));
                Assert.IsType<HardwareListPage>(main.CurrentPage);
                UiTest.WaitFor(() => !model.IsSending);

                this.feedback.Gate.SetResult();
                Assert.False(model.IsSent);
                Assert.Empty(this.feedback.Posts);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Not sent: why, under what was written, in the colour of a failure - the words kept, and Send
    // there to try again.
    [Fact]
    public void Feedback_not_sent_says_why_and_keeps_what_was_written()
    {
        this.feedback.Offline = true;

        UiTest.Run(() =>
        {
            (Window window, _, FeedbackPage page) = this.Open();

            try
            {
                Button send = page.FindControl<Button>("SendButton")!;
                TextBox text = page.FindControl<TextBox>("FeedbackBox")!;
                var touch = new Touch(window);
                FeedbackPageTests.Write(touch, window, text, "Hello");

                touch.Tap(send);
                UiTest.WaitFor(() => FeedbackPageTests.Problem(page) is { IsEffectivelyVisible: true });

                TextBlock problem = FeedbackPageTests.Problem(page)!;
                Assert.StartsWith("Not sent - could not reach", problem.Text, StringComparison.Ordinal);
                Assert.Same(page.FindResource(page.ActualThemeVariant, "Text_Fail_Fg"), problem.Foreground);
                Assert.Equal("Hello", text.Text);
                Assert.True(text.IsEffectivelyVisible && text.IsEffectivelyEnabled);
                Assert.True(send.IsEffectivelyVisible && send.IsEffectivelyEnabled);
                Assert.False(page.GetVisualDescendants().OfType<ProgressBar>().Single().IsEffectivelyVisible);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Return in the feedback starts a new line; in the address it adds none. And a long feedback
    // scrolls inside its box, its lines wrapped to the box's width and the last one in view: the
    // box does not grow, so what is typed stays at the top, above where the keyboard comes up.
    [Fact]
    public void Return_starts_a_new_line_and_a_long_feedback_scrolls_inside_its_box()
    {
        UiTest.Run(() =>
        {
            (Window window, _, FeedbackPage page) = this.Open();

            try
            {
                TextBox email = page.FindControl<TextBox>("EmailBox")!;
                TextBox text = page.FindControl<TextBox>("FeedbackBox")!;
                Button send = page.FindControl<Button>("SendButton")!;
                double sendAt = send.TranslatePoint(default, window)!.Value.Y;
                var touch = new Touch(window);

                FeedbackPageTests.Write(touch, window, text, "First line");
                FeedbackPageTests.Return(window);
                window.KeyTextInput("Second line");
                Dispatcher.UIThread.RunJobs();
                Assert.Equal("First line\nSecond line", text.Text);

                // A paragraph longer than the box is wide, then line after line.
                window.KeyTextInput(" -" + string.Concat(Enumerable.Repeat(" a word", 40)));

                for (int line = 1; line <= 20; line++)
                {
                    FeedbackPageTests.Return(window);
                    window.KeyTextInput($"Line {line}");
                }

                Dispatcher.UIThread.RunJobs();
                window.UpdateLayout();

                ScrollViewer inside = text.GetVisualDescendants().OfType<ScrollViewer>().Single();
                Assert.Equal(180, text.Bounds.Height);
                Assert.Equal(sendAt, send.TranslatePoint(default, window)!.Value.Y);
                Assert.True(inside.Extent.Height > inside.Viewport.Height * 2, $"The feedback ({inside.Extent.Height}) is longer than its box ({inside.Viewport.Height}).");
                Assert.True(inside.Extent.Width <= inside.Viewport.Width + 0.5, $"The feedback ({inside.Extent.Width}) is wrapped to its box's width ({inside.Viewport.Width}).");
                Assert.True(inside.Offset.Y + inside.Viewport.Height >= inside.Extent.Height - 1, $"The last line is in view: scrolled {inside.Offset.Y} of {inside.Extent.Height - inside.Viewport.Height}.");

                FeedbackPageTests.Write(touch, window, email, "me@example.com");
                FeedbackPageTests.Return(window);
                Assert.Equal("me@example.com", email.Text);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The page in the desktop's colours: what is asked in the muted text colour; the boxes in the
    // desktop's form colours, the same when touched; and Send its "Accept" button - white on green
    // once there is something to send, greyed by the theme before.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void Its_colours_are_the_desktops_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            (Window window, _, FeedbackPage page) = this.Open();
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                window.UpdateLayout();
                Color Resource(string key) => FeedbackPageTests.Colour(window.FindResource(variant, key) as IBrush);

                Assert.Equal(Resource("Bg"), FeedbackPageTests.Colour(page.Background));

                foreach (string asked in new[] { "Your email address - optional, but needed for a reply", "Your feedback" })
                    Assert.Equal(Resource("Text_Muted_Fg"), FeedbackPageTests.Colour(FeedbackPageTests.Text(page, asked).Foreground));

                // Those two alone: no note of what is sent under the form (owner request, 2026-12-15).
                Assert.Equal(
                    ["Your email address - optional, but needed for a reply", "Your feedback"],
                    page.GetVisualDescendants().OfType<TextBlock>().Where(block => block.Classes.Contains("rowDetail") && block.IsEffectivelyVisible).Select(block => block.Text));

                Button send = page.FindControl<Button>("SendButton")!;
                ContentPresenter sendDrawn = FeedbackPageTests.Presenter(send);
                Assert.False(send.IsEffectivelyEnabled);
                Assert.NotEqual(Resource("Button_Ok_Bg"), FeedbackPageTests.Colour(sendDrawn.Background));
                Assert.NotEqual(Resource("Button_Ok_Fg"), FeedbackPageTests.Colour(sendDrawn.Foreground));

                var touch = new Touch(window);

                foreach (TextBox box in new[] { page.FindControl<TextBox>("EmailBox")!, page.FindControl<TextBox>("FeedbackBox")! })
                {
                    Border drawn = box.GetVisualDescendants().OfType<Border>().Single(border => border.Name == "PART_BorderElement");
                    Assert.Equal(Resource("Form_Bg"), FeedbackPageTests.Colour(drawn.Background));
                    Assert.Equal(Resource("Form_Border"), FeedbackPageTests.Colour(drawn.BorderBrush));
                    Assert.Equal(Resource("Form_Fg"), FeedbackPageTests.Colour(box.Foreground));
                    Assert.Equal(Resource("Text_Muted_Fg"), FeedbackPageTests.Colour(box.PlaceholderForeground));

                    FeedbackPageTests.Write(touch, window, box, "Hello");
                    Assert.Equal(Resource("Form_Bg"), FeedbackPageTests.Colour(drawn.Background));
                    Assert.Equal(Resource("Form_Fg"), FeedbackPageTests.Colour(box.Foreground));
                }

                Assert.True(send.IsEffectivelyEnabled);
                Assert.Equal(Resource("Button_Ok_Bg"), FeedbackPageTests.Colour(sendDrawn.Background));
                Assert.Equal(Resource("Button_Ok_Fg"), FeedbackPageTests.Colour(sendDrawn.Foreground));
                Assert.Equal(Resource("Button_Ok_Border"), FeedbackPageTests.Colour(sendDrawn.BorderBrush));
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The app in a phone-sized window, the feedback page pushed on its first page as Settings'
    // "Send feedback" pushes it - without the slide, which headless time never finishes.
    // *** TEXT HELD DOWN HERE VIBRATED WITH "VIBRATION" OFF (code review, seen on Android 16, 2026-12-31). ***
    // A text box vibrates by itself when its text is held, on both phones, as nobody had told it not to. It
    // has no click, so "Click sound" alone gives nothing; and it is Avalonia's to give on Android too, where
    // only taps are given by hand.
    [Theory]
    [InlineData(false, false, false, FeedbackType.None)]
    [InlineData(true, false, false, FeedbackType.None)]
    [InlineData(false, true, false, FeedbackType.Haptic)]
    [InlineData(true, true, false, FeedbackType.Haptic)]
    [InlineData(true, false, true, FeedbackType.None)]
    [InlineData(true, true, true, FeedbackType.Haptic)]
    public void Text_held_down_vibrates_only_with_vibration_on(bool sound, bool vibration, bool byHand, FeedbackType expected)
    {
        (this.settings.TapSound, this.settings.TapVibration) = (sound, vibration);

        UiTest.Run(() =>
        {
            using GivenByHand? given = byHand ? new GivenByHand() : null;
            (Window window, _, FeedbackPage page) = this.Open();

            try
            {
                Assert.Equal(expected, PlatformFeedback.GetFeedbackType(page.FindControl<TextBox>("EmailBox")!));
                Assert.Equal(expected, PlatformFeedback.GetFeedbackType(page.FindControl<TextBox>("FeedbackBox")!));
            }
            finally
            {
                window.Close();
            }
        });
    }

    private (Window Window, MainView Main, FeedbackPage Page) Open()
    {
        var main = new MainView(this.server.ClientCachingIn(this.cache.Path), this.settings, this.feedback.Sender(), UsageServer.Off(this.settings)) { PageTransition = null, ModalTransition = null };
        var window = new Window { Width = 400, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        UiTest.WaitFor(() => main.CurrentPage is HardwareListPage);

        _ = main.OpenAsync(new FeedbackViewModel(this.feedback.Sender(), this.settings));
        Dispatcher.UIThread.RunJobs();
        return (window, main, Assert.IsType<FeedbackPage>(main.CurrentPage));
    }

    // A finger on the box, then the words typed on the keyboard it brings up.
    private static void Write(Touch touch, Window window, TextBox box, string words)
    {
        touch.Tap(box);
        Assert.True(box.IsFocused, $"The {box.Name} did not take the finger's focus.");

        window.KeyTextInput(words);
        Dispatcher.UIThread.RunJobs();
        Assert.Equal(words, box.Text);
    }

    private static Button Back(MainView main) =>
        main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "PART_BackButton");

    private static Rect At(Control control, Window window) => new(control.TranslatePoint(default, window)!.Value, control.Bounds.Size);

    private static TextBlock Text(FeedbackPage page, string text) =>
        page.GetVisualDescendants().OfType<TextBlock>().Single(block => block.Text == text);

    // The line saying why it was not sent - or none, before.
    private static TextBlock? Problem(FeedbackPage page) =>
        page.GetVisualDescendants().OfType<TextBlock>().SingleOrDefault(block => block.Text?.StartsWith("Not sent", StringComparison.Ordinal) == true);

    // The keyboard's Return.
    private static void Return(Window window)
    {
        window.KeyPress(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
        window.KeyRelease(Key.Enter, RawInputModifiers.None, PhysicalKey.Enter, null);
        Dispatcher.UIThread.RunJobs();
    }

    // What a button draws itself with.
    private static ContentPresenter Presenter(Button button) =>
        button.GetVisualDescendants().OfType<ContentPresenter>().First(presenter => presenter.Name == "PART_ContentPresenter");

    private static Color Colour(IBrush? brush) => Assert.IsAssignableFrom<ISolidColorBrush>(brush).Color;
}
