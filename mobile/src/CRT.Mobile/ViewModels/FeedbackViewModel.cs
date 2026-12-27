using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using CRT.Mobile.Data;

namespace CRT.Mobile.ViewModels;

// ###########################################################################################
// THE FEEDBACK PAGE, opened from Settings as About is (owner request, 2026-12-14; it was a sheet
// sliding up over the app): an address to answer (optional) and the feedback, sent as the
// desktop CRT's Feedback tab sends it (FeedbackSender). Once sent it thanks, and the back arrow
// leaves it.
//
// The address sent with is kept on the phone (PhoneSettings.FeedbackEmail) and written in the
// next time (owner request, 2026-12-11: "If the user puts an email address in the feedback, then
// do remember it"). It is kept when Send is pressed - one left empty then is forgotten - never
// when the page is left without sending.
//
// Feedback written and not sent is not lost when the page is left - a tap on the bar beside the
// back arrow goes back too: the page opened again while the app runs has it back, with the
// address it had (PhoneSettings.FeedbackDraft). Sent, left while it was being sent (it may
// have reached the server), or nothing written, it opens empty.
// ###########################################################################################
public sealed partial class FeedbackViewModel(FeedbackSender sender, PhoneSettings settings) : PageViewModel
{
    // Long enough for a slow line; the form is a few kilobytes.
    private static readonly TimeSpan SendTime = TimeSpan.FromSeconds(30);

    private bool leftWhileSending;

    public override string Title => "Feedback";

    [ObservableProperty]
    public partial string Email { get; set; } = settings.FeedbackDraft?.Email ?? settings.FeedbackEmail;

    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(FeedbackViewModel.SendCommand))]
    public partial string Text { get; set; } = settings.FeedbackDraft?.Text ?? string.Empty;

    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(FeedbackViewModel.SendCommand))]
    public partial bool IsSending { get; private set; }

    [ObservableProperty]
    public partial bool IsSent { get; private set; }

    // Why the last send did not go; null when it did, or before one.
    [ObservableProperty]
    public partial string? SendProblem { get; private set; }

    private bool CanSend => !this.IsSending && !this.IsSent && this.Text.Trim().Length > 0;

    protected override Task LoadCoreAsync() => Task.CompletedTask;

    // Left while it was being sent, it may have reached the server all the same: not kept, so it
    // is not offered to be sent twice.
    protected override void OnClosed() =>
        settings.FeedbackDraft = this.IsSent || this.leftWhileSending || this.IsSending || this.Text.Trim().Length == 0
            ? null
            : (this.Email, this.Text);

    [RelayCommand(CanExecute = nameof(FeedbackViewModel.CanSend))]
    private async Task Send()
    {
        this.IsSending = true;
        this.SendProblem = null;

        settings.FeedbackEmail = this.Email.Trim();
        settings.Save();

        try
        {
            // Given up after SendTime, or once the page is left: going back while it sends stops
            // the send, as the page leaving disposes this model - a stalled line once held the
            // feedback open for up to SendTime (2026-12-11). A post that already reached the
            // server is mailed all the same; that cannot be told from here.
            using var stop = CancellationTokenSource.CreateLinkedTokenSource(this.Closing);
            stop.CancelAfter(FeedbackViewModel.SendTime);
            this.SendProblem = await sender.SendAsync(this.Email, this.Text, stop.Token);
            this.IsSent = this.SendProblem is null;
        }
        catch (OperationCanceledException) when (this.Closing.IsCancellationRequested)
        {
            // The page is left: nobody is there to tell. Said for OnClosed, which may come after
            // this (the send's end comes at once) - or before, while it is still sending.
            this.leftWhileSending = true;
        }
        catch (Exception e) when (e is HttpRequestException or OperationCanceledException)
        {
            this.SendProblem = "Not sent - could not reach classic-repair-toolbox.dk. Check the connection, and try again.";
        }
        finally
        {
            this.IsSending = false;
        }
    }
}
