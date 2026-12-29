using System.Net;
using System.Text;
using CRT.Mobile.Data;

namespace CRT.Mobile.Tests.Data;

// The handler the Android app names for its requests. Its connection is handed over by the test, so
// nothing here touches a network.
public sealed class PlatformHttpTests
{
    // *** ANDROID'S OWN HANDLER NEVER GAVE A STALLED DOWNLOAD UP, AND ENDED A CANCELLED REQUEST IN A WAY
    // THE APP DID NOT CATCH (2026-12-29). *** Through this one both end as the pages expect: cancelled.
    [Theory]
    [InlineData("")]
    [InlineData("HTTP/1.1 200 OK\r\nContent-Length: 1000\r\n\r\nx")]
    public async Task A_request_that_gets_no_further_can_be_cancelled(string answer)
    {
        using HttpClient http = PlatformHttpTests.Answering(answer, out _);
        using var stop = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            using HttpResponseMessage response = await http.GetAsync("http://data.example/", HttpCompletionOption.ResponseHeadersRead, stop.Token);
            await using Stream body = await response.Content.ReadAsStreamAsync(stop.Token);
            await body.CopyToAsync(Stream.Null, stop.Token);
        });
    }

    // A board's file is some 750 KB, about a seventh of it compressed: asked for so, as Android's and
    // iOS's own handlers do by themselves.
    [Fact]
    public async Task It_asks_for_compressed_answers()
    {
        using HttpClient http = PlatformHttpTests.Answering("HTTP/1.1 204 No Content\r\n\r\n", out Func<string> asked);
        using HttpResponseMessage response = await http.GetAsync("http://data.example/", TestContext.Current.CancellationToken);

        Assert.Equal(HttpStatusCode.NoContent, response.StatusCode);
        Assert.Contains("Accept-Encoding: gzip", asked(), StringComparison.Ordinal);
    }

    // *** ON A WI-FI THAT LETS NOTHING OUT BUT THROUGH A PROXY THE ANDROID APP GOT NOTHING (code review,
    // seen on Android 16, 2026-12-29). *** The proxy handed over is where its requests go; without one,
    // straight to the server.
    [Theory]
    [InlineData(null, "data.example:80", "GET / HTTP/1.1")]
    [InlineData("http://proxy.example:3128", "proxy.example:3128", "GET http://data.example/ HTTP/1.1")]
    public async Task Its_requests_go_through_the_proxy_it_is_given(string? proxy, string connectedTo, string request)
    {
        var connection = new Connection(Encoding.ASCII.GetBytes("HTTP/1.1 204 No Content\r\n\r\n"));
        string? connected = null;
        var handler = Assert.IsType<SocketsHttpHandler>(PlatformHttp.DotNet(proxy is null ? null : new WebProxy(proxy)));
        handler.ConnectCallback = (context, _) =>
        {
            connected = $"{context.DnsEndPoint.Host}:{context.DnsEndPoint.Port}";
            return ValueTask.FromResult<Stream>(connection);
        };

        using var http = new HttpClient(handler);
        using HttpResponseMessage response = await http.GetAsync("http://data.example/", TestContext.Current.CancellationToken);

        Assert.Equal(connectedTo, connected);
        Assert.StartsWith(request, connection.Asked, StringComparison.Ordinal);
    }

    private static HttpClient Answering(string answer, out Func<string> asked)
    {
        var connection = new Connection(Encoding.ASCII.GetBytes(answer));
        var handler = Assert.IsType<SocketsHttpHandler>(PlatformHttp.DotNet());
        handler.ConnectCallback = (_, _) => ValueTask.FromResult<Stream>(connection);
        asked = () => connection.Asked;
        return new HttpClient(handler);
    }

    // Takes what is sent, gives the answer, and then goes quiet without being closed - by the server:
    // closed at this end, which is how the handler gives a request up, a read waiting on it fails, as
    // a socket's does.
    private sealed class Connection(byte[] answer) : Stream
    {
        private readonly MemoryStream sent = new();
        private readonly TaskCompletionSource askedFor = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly CancellationTokenSource closed = new();
        private int given;

        public string Asked => Encoding.ASCII.GetString(this.sent.ToArray());

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            using var ended = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, this.closed.Token);

            try
            {
                await this.askedFor.Task.WaitAsync(ended.Token);

                if (this.given == answer.Length)
                    await Task.Delay(Timeout.Infinite, ended.Token);
            }
            catch (OperationCanceledException) when (this.closed.IsCancellationRequested)
            {
                throw new IOException("The connection was closed.");
            }

            int count = Math.Min(buffer.Length, answer.Length - this.given);
            answer.AsMemory(this.given, count).CopyTo(buffer);
            this.given += count;
            return count;
        }

        public override async ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            await this.sent.WriteAsync(buffer, cancellationToken);
            this.askedFor.TrySetResult();
        }

        protected override void Dispose(bool disposing)
        {
            this.closed.Cancel();
            base.Dispose(disposing);
        }

        public override void Flush()
        {
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
