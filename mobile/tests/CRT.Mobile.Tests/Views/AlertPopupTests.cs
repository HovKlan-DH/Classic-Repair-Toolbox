using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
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

// ###########################################################################################
// THE QUESTION ASKED OVER THE WHOLE SCREEN (AlertPopup, MainView.ConfirmAsync), as the phone
// shows it: fading in with its card growing into place, and out again. The other tests turn the
// fade off (MainView's ModalTransition null) - here it is on, as on the phone, and real time is
// let pass between frames for it to finish.
// ###########################################################################################
public sealed class AlertPopupTests : IDisposable
{
    private readonly TempFolder cache = new();
    private readonly FakeServer server = Fixtures.ServerWithBoard();
    private readonly PhoneSettings settings = new();

    public void Dispose()
    {
        this.server.Dispose();
        this.cache.Dispose();
    }

    // Asked, the popup takes every touch at once - while it is still fading in, the page behind
    // is not tapped - and ends dimmed, its card at its size. Answered, the taps go through to the
    // page again while it fades out, and it is then taken away.
    [Fact]
    public void It_takes_every_touch_as_it_fades_in_and_lets_them_through_as_it_fades_out()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start();

            try
            {
                var touch = new Touch(window);
                Button settings = main.GetVisualDescendants().OfType<Button>().Single(button => button.Name == "SettingsRow");
                Task<bool> asked = main.ConfirmAsync("Delete downloaded data?", "This deletes it.", "Delete");
                AlertPopup alert = AlertPopupTests.Popup(main);
                Border dim = alert.FindControl<Border>("Dim")!;
                Border card = alert.FindControl<Border>("Card")!;

                // Fading in: a tap on the Settings row behind it opens nothing.
                AlertPopupTests.Frame();
                Assert.True(dim.Opacity < 1, $"The dim is at {dim.Opacity} at once.");
                Assert.True(card.RenderTransform!.Value.M11 > 1, $"The card is at {card.RenderTransform.Value.M11} times its size at once.");
                touch.Tap(settings);
                Assert.IsType<HardwareListPage>(main.CurrentPage);
                Assert.False(asked.IsCompleted);

                // Faded in.
                AlertPopupTests.Pass(TimeSpan.FromMilliseconds(300));
                Assert.Equal(1, dim.Opacity);
                Assert.Equal(270, card.Bounds.Width);
                Assert.Equal(1, card.RenderTransform!.Value.M11, precision: 6);

                // Answered: fading out, the Settings row behind it is tapped.
                touch.Tap(alert.FindControl<Button>("CancelButton")!);
                Assert.Contains(alert, OverlayLayer.GetOverlayLayer(main)!.Children);
                Assert.False(alert.IsHitTestVisible);
                touch.Tap(settings);
                UiTest.WaitFor(() => main.CurrentPage is SettingsPage);

                UiTest.WaitFor(() => asked.IsCompleted);
                Assert.False(asked.Result);
                Assert.Empty(OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>());
            }
            finally
            {
                window.Close();
            }
        });
    }

    // One question at a time: asked again while one is open - "Delete downloaded data" tapped
    // twice - the second is answered no at once and shows nothing, and the first is still there
    // to answer.
    [Fact]
    public void A_question_asked_while_another_is_open_is_answered_no_and_the_first_stays()
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(fade: false);

            try
            {
                Task<bool> first = main.ConfirmAsync("Delete downloaded data?", "This deletes it.", "Delete");
                AlertPopup alert = AlertPopupTests.Popup(main);
                AlertPopupTests.Frame();

                Task<bool> second = main.ConfirmAsync("Something else?", "Another question.", "Do it");
                Assert.True(second.IsCompleted);
                Assert.False(second.Result);
                Assert.Same(alert, AlertPopupTests.Popup(main));
                Assert.Equal("Delete downloaded data?", alert.FindControl<TextBlock>("TitleText")!.Text);
                Assert.False(first.IsCompleted);

                new Touch(window).Tap(alert.FindControl<Button>("ActionButton")!);
                UiTest.WaitFor(() => first.IsCompleted);
                Assert.True(first.Result);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // Each half of the card's bottom row answers from edge to edge, as an iPhone's alert does:
    // a finger near the card's corner is on its button, not on the dim beside it.
    [Theory]
    [InlineData("CancelButton", false)]
    [InlineData("ActionButton", true)]
    public void Each_button_answers_from_edge_to_edge_of_its_half(string name, bool answer)
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(fade: false);

            try
            {
                Task<bool> asked = main.ConfirmAsync("Delete downloaded data?", "This deletes it.", "Delete");
                AlertPopup alert = AlertPopupTests.Popup(main);
                Border card = alert.FindControl<Border>("Card")!;
                Button button = alert.FindControl<Button>(name)!;
                AlertPopupTests.Frame();

                // Its half of the card, the full row high.
                Assert.Equal(44, button.Bounds.Height);
                Assert.Equal((card.Bounds.Width - 2 - 1) / 2, button.Bounds.Width, tolerance: 1);

                // Tapped 3 points in from the card's outer corner.
                bool left = name == "CancelButton";
                var corner = new Point(left ? 3 : button.Bounds.Width - 3, button.Bounds.Height - 3);
                var touch = new Touch(window);
                touch.Release(button, touch.Press(button, corner), corner);

                UiTest.WaitFor(() => asked.IsCompleted);
                Assert.Equal(answer, asked.Result);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The desktop CRT's colours for its dimmed window and its card (the Tour_ brushes), its
    // action red as a failure is - in either theme.
    [Theory]
    [InlineData("Light")]
    [InlineData("Dark")]
    public void It_has_the_desktops_dim_and_card_colours_in_either_theme(string theme)
    {
        UiTest.Run(() =>
        {
            (Window window, MainView main) = this.Start(fade: false);
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            window.RequestedThemeVariant = variant;

            try
            {
                _ = main.ConfirmAsync("Delete downloaded data?", "This deletes it.", "Delete");
                AlertPopup alert = AlertPopupTests.Popup(main);
                Dispatcher.UIThread.RunJobs();
                Border card = alert.FindControl<Border>("Card")!;

                IBrush Resource(string key) => Assert.IsAssignableFrom<IBrush>(window.FindResource(variant, key));

                Assert.Equal(Resource("Tour_Dim"), alert.FindControl<Border>("Dim")!.Background);
                Assert.Equal(Resource("Tour_Card_Bg"), card.Background);
                Assert.Equal(Resource("Tour_Card_Border"), card.BorderBrush);
                Assert.Equal(Resource("Tour_Card_Fg"), alert.FindControl<TextBlock>("TitleText")!.Foreground);
                Assert.Equal(Resource("Tour_Card_Fg"), alert.FindControl<TextBlock>("MessageText")!.Foreground);
                Assert.Equal(Resource("Text_Fail_Fg"), alert.FindControl<TextBlock>("ActionText")!.Foreground);
            }
            finally
            {
                window.Close();
            }
        });
    }

    // The app with its first page up - fading its popups as on the phone, or not.
    private (Window Window, MainView Main) Start(bool fade = true)
    {
        var main = new MainView(this.server.ClientCachingIn(this.cache.Path), this.settings, new FeedbackServer().Sender(), UsageServer.Off(this.settings)) { PageTransition = null };

        if (!fade)
            main.ModalTransition = null;

        var window = new Window { Width = 400, Height = 800, Content = main };
        window.Show();
        Dispatcher.UIThread.RunJobs();
        UiTest.WaitFor(() => main.CurrentPage is HardwareListPage);
        return (window, main);
    }

    private static AlertPopup Popup(MainView main) =>
        Assert.Single(OverlayLayer.GetOverlayLayer(main)!.Children.OfType<AlertPopup>());

    // A frame drawn, and what it set off run.
    private static void Frame()
    {
        AvaloniaHeadlessPlatform.ForceRenderTimerTick();
        Dispatcher.UIThread.RunJobs();
    }

    // Real time let pass, frames drawn through it: a fade's clock is the frames'.
    private static void Pass(TimeSpan time)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();

        while (clock.Elapsed < time)
        {
            Thread.Sleep(16);
            AlertPopupTests.Frame();
        }

        AlertPopupTests.Frame();
    }
}
