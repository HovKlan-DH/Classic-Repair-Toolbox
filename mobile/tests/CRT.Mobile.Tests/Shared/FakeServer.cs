using System.Net;
using System.Net.Http.Headers;
using System.Text;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Shared;

// A stand-in for classic-repair-toolbox.dk: answers from the files put in it, honours ETags,
// and can be taken offline, made to fail, or held until a test lets it answer.
internal sealed class FakeServer : HttpMessageHandler
{
    public static readonly Uri Root = new("https://data.example/app-data-v4/Data/");

    private readonly Dictionary<string, (byte[] Body, string? ETag)> files = [];

    // Every request, as (path, the ETag it sent in If-None-Match).
    public List<(string Path, string? IfNoneMatch)> Requests { get; } = [];

    public bool Offline { get; set; }

    public HttpStatusCode? FailWith { get; set; }

    // While set, every answer waits for it.
    public TaskCompletionSource? Gate { get; set; }

    // While set, the answers for stored files (pictures, datasheets) wait for it.
    public TaskCompletionSource? FilesGate { get; set; }

    // While set, a file's answer sends its first byte, and then nothing more, ever - a connection
    // gone quiet without being closed.
    public bool StallsMidBody { get; set; }

    // While set, a file's answer sends its first byte, and then the connection is lost, as .NET's own
    // handler tells of it.
    public bool LosesConnectionMidBody { get; set; }

    // While set, as the real server's Apache with its answers compressed: the ETag sent has
    // "-gzip" added, and only the tag without it matches when it comes back.
    public bool AddsGzipToTags { get; set; }

    public void Put(string treePath, string body, string? etag = null) => this.Put(treePath, Encoding.UTF8.GetBytes(body), etag);

    public void Put(string treePath, byte[] body, string? etag = null) =>
        this.files[DataTree.AddressOf(FakeServer.Root, treePath).AbsolutePath] = (body, etag);

    public DataClient ClientCachingIn(string folder) => new(new HttpClient(this), FakeServer.Root, folder);

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        string path = request.RequestUri!.AbsolutePath;

        lock (this.Requests)
            this.Requests.Add((path, request.Headers.IfNoneMatch.FirstOrDefault()?.Tag));

        if (this.Gate is { } gate)
            await gate.Task;

        if (this.FilesGate is { } filesGate && path.Contains("/Files/", StringComparison.Ordinal))
            await filesGate.Task;

        if (this.Offline)
            throw new HttpRequestException("No network.");

        if (this.FailWith is { } status)
            return new HttpResponseMessage(status);

        if (!this.files.TryGetValue(path, out (byte[] Body, string? ETag) file))
            return new HttpResponseMessage(HttpStatusCode.NotFound);

        if (file.ETag is { } etag && request.Headers.IfNoneMatch.Any(t => t.Tag == etag))
            return new HttpResponseMessage(HttpStatusCode.NotModified);

        var response = new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = this.StallsMidBody || this.LosesConnectionMidBody ? new StreamContent(new StallingStream(file.Body[0], this.LosesConnectionMidBody)) : new ByteArrayContent(file.Body),
        };

        if (file.ETag is { } tag)
            response.Headers.ETag = new EntityTagHeaderValue(this.AddsGzipToTags ? tag[..^1] + "-gzip\"" : tag);

        return response;
    }

    private sealed class StallingStream(byte first, bool lost) : Stream
    {
        private bool sent;

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            if (!this.sent)
            {
                this.sent = true;
                buffer.Span[0] = first;
                return 1;
            }

            if (lost)
                throw new HttpIOException(HttpRequestError.ResponseEnded, "The response ended prematurely, with at least 996 additional bytes expected.");

            await Task.Delay(Timeout.Infinite, cancellationToken);
            return 0;
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
