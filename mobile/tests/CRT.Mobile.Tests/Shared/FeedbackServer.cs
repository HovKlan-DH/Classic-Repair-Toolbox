using System.Net;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Shared;

// A stand-in for the feedback address: writes down each form posted to it, field by field, and
// answers as told - "Success", as the real one does, unless a test says otherwise.
internal sealed class FeedbackServer : HttpMessageHandler
{
    public static readonly Uri Address = new("https://feedback.example/api/feedback");

    public List<(HttpMethod Method, Uri Address, string? ContentType, Dictionary<string, string> Fields)> Posts { get; } = [];

    public HttpStatusCode Status { get; set; } = HttpStatusCode.OK;

    public string Answer { get; set; } = "Success";

    public bool Offline { get; set; }

    // While set, every answer waits for it.
    public TaskCompletionSource? Gate { get; set; }

    public FeedbackSender Sender(string version = "test 1.0", string hardware = "test phone", string os = "1.0") =>
        new(new HttpClient(this), FeedbackServer.Address, version, hardware, os);

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (this.Gate is { } gate)
            await gate.Task.WaitAsync(cancellationToken);

        if (this.Offline)
            throw new HttpRequestException("No network.");

        var fields = new Dictionary<string, string>();

        if (request.Content is MultipartFormDataContent form)
        {
            foreach (HttpContent part in form)
                fields[part.Headers.ContentDisposition!.Name!.Trim('"')] = await part.ReadAsStringAsync(cancellationToken);
        }

        this.Posts.Add((request.Method, request.RequestUri!, request.Content?.Headers.ContentType?.MediaType, fields));
        return new HttpResponseMessage(this.Status) { Content = new StringContent(this.Answer) };
    }
}
