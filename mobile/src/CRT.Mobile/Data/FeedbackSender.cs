namespace CRT.Mobile.Data;

// ###########################################################################################
// FEEDBACK FROM THE PHONE (owner request, 2026-12-11: "for the user to be able to provide
// feedback directly from the application - just like the feedback tab in the CRT application,
// though it should be more simple here"): the form the desktop CRT's Feedback tab posts, to the
// same address, which mails it to the project owner - the desktop's CRT.Data/FeedbackContract,
// its field names, address and "Success" answer copied here, as this app shares no code with it.
// When the desktop's contract changes, this changes with it.
//
// Only the text, the address typed (optional - the mail's Reply-To) and the version: no
// attachments, no logs. The version says it came from the phone app - the server makes the
// mail's subject "Feedback from CRT <version>", so "Feedback from CRT mobile version
// 1.1.0-alpha.1" (owner request, 2026-12-17: "mobile" rather than "iPhone", as it comes from
// iPads too). And the device it came from - "iPhone 13 mini" and "26.6.2" (the same request;
// ThisDevice) - in two fields of their own, which the mail shows at its top, "Hardware:" and
// "OS:" under "From:" (owner request, 2026-12-17: not in the sender's words' panel, where they
// stood when the app put them under the text). The server takes them from 24.1.0 on, and the live
// server's patch 12.1.2 does; any other reads past them, and its mail then names no device.
// ###########################################################################################
public sealed class FeedbackSender(HttpClient http, Uri address, string version, string hardware, string os)
{
    // CRT.App's AppConfig.CrtServerBaseUrl + "/" + FeedbackContract.PathUnderApi.
    public static readonly Uri LiveAddress = new("https://classic-repair-toolbox.dk/api/feedback");

    // FeedbackContract's field names - the device's two optional, which the desktop's Feedback tab
    // never sends.
    internal const string EmailField = "email";
    internal const string FeedbackField = "feedback";
    internal const string VersionField = "version";
    internal const string HardwareField = "hardware";
    internal const string OsField = "os";

    // FeedbackContract.SuccessAnswer: the start of the answer when the mail went.
    private const string SuccessAnswer = "Success";

    // As much of a refusal's text as is shown: the server's own words, such as "There is nothing
    // to send." - plain text, shown as text.
    private const int MaximumAnswerShown = 200;

    // "mobile version 1.1.0-alpha.1" - the server keeps 40 characters of it.
    public static string VersionLine(string appVersion) => $"mobile version {appVersion}";

    // Null when it was sent; otherwise why not, as the person sending it meets it.
    public async Task<string?> SendAsync(string email, string text, CancellationToken cancel)
    {
        using var form = new MultipartFormDataContent
        {
            { new StringContent(email.Trim()), FeedbackSender.EmailField },
            { new StringContent(text.Trim()), FeedbackSender.FeedbackField },
            { new StringContent(version), FeedbackSender.VersionField },
            { new StringContent(hardware), FeedbackSender.HardwareField },
            { new StringContent(os), FeedbackSender.OsField },
        };

        using HttpResponseMessage response = await http.PostAsync(address, form, cancel);
        string answer = (await response.Content.ReadAsStringAsync(cancel)).Trim();

        if (response.IsSuccessStatusCode && answer.StartsWith(FeedbackSender.SuccessAnswer, StringComparison.OrdinalIgnoreCase))
            return null;

        string said = answer.Length > FeedbackSender.MaximumAnswerShown ? answer[..FeedbackSender.MaximumAnswerShown] + "..." : answer;

        return said.Length > 0
            ? $"Not sent - the server answered: {said}"
            : $"Not sent - the server answered {(int)response.StatusCode}. Try again later.";
    }
}
