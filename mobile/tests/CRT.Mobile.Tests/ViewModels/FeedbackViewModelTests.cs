using CRT.Mobile.Data;
using CRT.Mobile.Tests.Shared;
using CRT.Mobile.ViewModels;

namespace CRT.Mobile.Tests.ViewModels;

public sealed class FeedbackViewModelTests : IDisposable
{
    private readonly FeedbackServer server = new();
    private readonly TempFolder folder = new();

    public void Dispose() => this.folder.Dispose();

    private string SettingsFile => Path.Combine(this.folder.Path, "settings.json");

    // The address sent with is written in the next time, after the app has started again - and
    // one left empty is forgotten; a page left without sending keeps nothing.
    [Fact]
    public async Task The_address_sent_with_is_there_next_time()
    {
        using (var first = new FeedbackViewModel(this.server.Sender(), PhoneSettings.Load(this.SettingsFile)))
        {
            Assert.Equal(string.Empty, first.Email);
            first.Email = "  me@example.com ";
            first.Text = "Hello";
            await first.SendCommand.ExecuteAsync(null);
        }

        using (var next = new FeedbackViewModel(this.server.Sender(), PhoneSettings.Load(this.SettingsFile)))
        {
            Assert.Equal("me@example.com", next.Email);

            // Left with the back arrow: MainView disposes the page.
            next.Email = "other@example.com";
        }

        using (var unanswered = new FeedbackViewModel(this.server.Sender(), PhoneSettings.Load(this.SettingsFile)))
        {
            Assert.Equal("me@example.com", unanswered.Email);

            unanswered.Email = string.Empty;
            unanswered.Text = "Without an answer, please.";
            await unanswered.SendCommand.ExecuteAsync(null);
        }

        using var emptied = new FeedbackViewModel(this.server.Sender(), PhoneSettings.Load(this.SettingsFile));
        Assert.Equal(string.Empty, emptied.Email);
    }

    [Fact]
    public async Task Feedback_is_sent_once_there_is_text()
    {
        using var page = new FeedbackViewModel(this.server.Sender(), new PhoneSettings());
        Assert.False(page.SendCommand.CanExecute(null));

        page.Text = "   ";
        Assert.False(page.SendCommand.CanExecute(null));

        page.Email = "me@example.com";
        page.Text = "The C64 board list is great.";
        Assert.True(page.SendCommand.CanExecute(null));

        await page.SendCommand.ExecuteAsync(null);

        Assert.True(page.IsSent);
        Assert.Null(page.SendProblem);
        Assert.False(page.SendCommand.CanExecute(null));
        Dictionary<string, string> fields = Assert.Single(this.server.Posts).Fields;
        Assert.Equal("The C64 board list is great.", fields["feedback"]);
        Assert.Equal("test phone", fields["hardware"]);
        Assert.Equal("1.0", fields["os"]);
    }

    // *** THE FEEDBACK COULD NOT BE LEFT WHILE SENDING (2026-12-11). *** On a stalled line it was
    // held open for up to 30 seconds. Going back stops the send: the page leaving disposes its
    // model, as MainView does.
    [Fact]
    public async Task Going_back_while_the_feedback_is_being_sent_stops_the_send()
    {
        var page = new FeedbackViewModel(this.server.Sender(), new PhoneSettings()) { Text = "Hello" };
        this.server.Gate = new TaskCompletionSource();

        Task sending = page.SendCommand.ExecuteAsync(null);
        Assert.True(page.IsSending);

        page.Dispose();

        await sending.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);
        this.server.Gate.SetResult();
        Assert.False(page.IsSent);
        Assert.Empty(this.server.Posts);
    }

    [Fact]
    public async Task Feedback_not_sent_says_why_and_keeps_what_was_written_to_try_again()
    {
        using var page = new FeedbackViewModel(this.server.Sender(), new PhoneSettings()) { Text = "Hello" };
        this.server.Offline = true;

        await page.SendCommand.ExecuteAsync(null);

        Assert.False(page.IsSent);
        Assert.Contains("could not reach", page.SendProblem);
        Assert.Equal("Hello", page.Text);
        Assert.True(page.SendCommand.CanExecute(null));

        this.server.Offline = false;
        this.server.Status = System.Net.HttpStatusCode.TooManyRequests;
        this.server.Answer = string.Empty;
        await page.SendCommand.ExecuteAsync(null);
        Assert.Equal("Not sent - the server answered 429. Try again later.", page.SendProblem);

        this.server.Status = System.Net.HttpStatusCode.OK;
        this.server.Answer = "Success";
        await page.SendCommand.ExecuteAsync(null);
        Assert.True(page.IsSent);
        Assert.Null(page.SendProblem);
    }

    // Feedback written and not sent is not lost when the page is left - a tap on the bar beside
    // the back arrow goes back too: opened again, it has the text and the address it had. Never
    // in the settings file; sent, the page opens empty again with the address sent with.
    [Fact]
    public async Task Feedback_left_unsent_is_there_again_when_the_page_is_opened_again()
    {
        PhoneSettings settings = PhoneSettings.Load(this.SettingsFile);
        settings.FeedbackEmail = "saved@example.com";

        using (var first = new FeedbackViewModel(this.server.Sender(), settings))
        {
            first.Email = "draft@example.com";
            first.Text = "The U7 pinout is half written";
        }

        Assert.False(File.Exists(this.SettingsFile) && File.ReadAllText(this.SettingsFile).Contains("half written", StringComparison.Ordinal));

        using (var again = new FeedbackViewModel(this.server.Sender(), settings))
        {
            Assert.Equal("draft@example.com", again.Email);
            Assert.Equal("The U7 pinout is half written", again.Text);
            Assert.True(again.SendCommand.CanExecute(null));

            again.Text += ", now whole.";
            await again.SendCommand.ExecuteAsync(null);
            Assert.True(again.IsSent);
        }

        Assert.Equal("The U7 pinout is half written, now whole.", Assert.Single(this.server.Posts).Fields["feedback"]);

        using var afterSending = new FeedbackViewModel(this.server.Sender(), settings);
        Assert.Equal("draft@example.com", afterSending.Email);
        Assert.Equal(string.Empty, afterSending.Text);
    }

    // Left while it was being sent, the feedback may have reached the server all the same: it is
    // not offered to be sent a second time.
    [Fact]
    public async Task Feedback_left_while_it_was_being_sent_is_not_kept()
    {
        var settings = new PhoneSettings();
        var page = new FeedbackViewModel(this.server.Sender(), settings) { Text = "Sent, or not?" };
        this.server.Gate = new TaskCompletionSource();

        Task sending = page.SendCommand.ExecuteAsync(null);
        Assert.True(page.IsSending);
        page.Dispose();
        await sending.WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken);
        this.server.Gate.SetResult();

        Assert.Null(settings.FeedbackDraft);
        using var again = new FeedbackViewModel(this.server.Sender(), settings);
        Assert.Equal(string.Empty, again.Text);
    }

    // The same as in the app, where the send's end comes back on the UI thread: the page is
    // closed while it is still sending.
    [Fact]
    public void Feedback_left_while_it_was_being_sent_is_not_kept_with_the_send_still_going()
    {
        UiTest.Run(() =>
        {
            var settings = new PhoneSettings();
            var page = new FeedbackViewModel(this.server.Sender(), settings) { Text = "Sent, or not?" };
            this.server.Gate = new TaskCompletionSource();

            Task sending = page.SendCommand.ExecuteAsync(null);
            Assert.True(page.IsSending);
            page.Dispose();

            Assert.True(page.IsSending);
            Assert.Null(settings.FeedbackDraft);
            UiTest.WaitFor(() => sending.IsCompleted);
            this.server.Gate.SetResult();
            Assert.Null(settings.FeedbackDraft);
        });
    }

    // Only the address changed, nothing written: nothing is kept, and the next page has the
    // address sent with last - as before.
    [Fact]
    public void A_page_left_with_nothing_written_keeps_nothing()
    {
        var settings = new PhoneSettings { FeedbackEmail = "saved@example.com" };

        using (var first = new FeedbackViewModel(this.server.Sender(), settings))
        {
            first.Email = "other@example.com";
            first.Text = "   ";
        }

        Assert.Null(settings.FeedbackDraft);

        using var again = new FeedbackViewModel(this.server.Sender(), settings);
        Assert.Equal("saved@example.com", again.Email);
        Assert.Equal(string.Empty, again.Text);
    }
}
