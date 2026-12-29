using Avalonia.Animation;
using Avalonia.Animation.Easings;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media.Transformation;
using CRT.Mobile.Logic;

namespace CRT.Mobile.Views;

// ###########################################################################################
// The question asked over the whole screen (AlertPopup.axaml): Answered ends true for the
// action, false for Cancel. Shown and taken away by MainView.ConfirmAsync, fading in with the
// card growing into place, as an iPhone's alert comes - or at once where nothing would move
// (the tests: headless time never finishes a fade).
// ###########################################################################################
public partial class AlertPopup : UserControl
{
    private static readonly TimeSpan FadeTime = TimeSpan.FromMilliseconds(200);

    private readonly TaskCompletionSource<bool> answer = new(TaskCreationOptions.RunContinuationsAsynchronously);

    public AlertPopup()
    {
        this.InitializeComponent();
        this.CancelButton.Click += (_, _) => this.Cancel();
        this.ActionButton.Click += (_, _) => this.answer.TrySetResult(true);
        TapFeedback.FollowButtonsIn(this);
    }

    // Answered as Cancel is - by Escape too, in the desktop preview (App.GoBackOnEscape).
    public void Cancel() => this.answer.TrySetResult(false);

    public AlertPopup(string title, string message, string action)
        : this()
    {
        this.TitleText.Text = title;
        this.MessageText.Text = message;
        this.ActionText.Text = action;
    }

    public Task<bool> Answered => this.answer.Task;

    // The click or vibration Settings chose: the popup is over the app, not in it, so MainView's
    // own style for every button does not reach it.
    public void GiveFeedback(FeedbackType feedback)
    {
        PlatformFeedback.SetFeedbackType(this.CancelButton, feedback);
        PlatformFeedback.SetFeedbackType(this.ActionButton, feedback);
    }

    // Called once it is added to the screen.
    public void Show(bool fade)
    {
        if (!fade)
            return;

        this.Dim.Opacity = 0;
        this.Card.RenderTransform = TransformOperations.Parse("scale(1.1)");

        // Faded in once laid out: just added, its dim and card are not on the screen yet - they
        // come with its first layout - and Avalonia fades only what is, so they appeared at once
        // (found 2026-12-14, AlertPopupTests).
        if (this.IsLoaded)
            this.FadeIn();
        else
            this.Loaded += this.FadeInOnceLoaded;
    }

    private void FadeInOnceLoaded(object? sender, RoutedEventArgs e)
    {
        this.Loaded -= this.FadeInOnceLoaded;
        this.FadeIn();
    }

    private void FadeIn()
    {
        this.Dim.Transitions = [new DoubleTransition { Property = OpacityProperty, Duration = AlertPopup.FadeTime, Easing = new CubicEaseOut() }];
        this.Card.Transitions = [new TransformOperationsTransition { Property = RenderTransformProperty, Duration = AlertPopup.FadeTime, Easing = new CubicEaseOut() }];
        this.Dim.Opacity = 1;
        this.Card.RenderTransform = TransformOperations.Parse("scale(1)");
    }

    // Ends when it may be taken away. Taps go through to the page while it fades out.
    public async Task HideAsync(bool fade)
    {
        this.IsHitTestVisible = false;

        if (!fade)
            return;

        this.Dim.Opacity = 0;
        await Task.Delay(AlertPopup.FadeTime);
    }
}
