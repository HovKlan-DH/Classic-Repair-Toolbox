namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // *** SO MANY CAPTURES' BODIES ARE READ AT ONCE, AND NO MORE (code review, 2026-11-28, Security). *** A capture is read
    // whole into memory before its checksum and picture are checked - up to 4 MB a request, a recording's. Until server 17.0.0 only a signed-in
    // account got that far; since then a collection's key is all it takes, and anybody makes one, so a script holding a few
    // thousand slow uploads open at once could take the small box's memory. So the upload route reads a body only holding a
    // permit of this gate: at most `total` at once from everybody - the next waits up to `wait` for one - and at most
    // `perConnection` at once from one internet connection, refused at once beyond that (CRT sends its captures one by one).
    // The flow then takes the pictures' lock anyway, so more at once would gain nothing.
    // ###########################################################################################
    public sealed class CollectionUploadGate(int total, int perConnection, TimeSpan wait)
    {
        private readonly SemaphoreSlim thisTotal = new(total, total);

        private readonly Dictionary<string, int> thisByConnection = new(StringComparer.Ordinal);

        private readonly Lock thisLock = new();

        public const string Busy = "Many captures are being shared at this moment - try again in a minute.";

        // The connection's own two in use - said as that, never as the server being busy (code review, 2026-11-28: behind a
        // mobile carrier's shared address, an idle server read as a busy one).
        public const string ConnectionBusy =
            "Your internet connection is sending two captures to the server already - wait for them, then share again.";

        public const string TooSlow = "The capture arrived too slowly - share the collection again.";

        // ###########################################################################################
        // *** A BODY IS READ UNDER A DEADLINE, AND AT A RATE (third code review, 2026-11-28, Security). *** A permit held while a
        // body trickles in held it for as long as the sender liked: 8 connections each sending 2 uploads at 300 bytes a second -
        // above Kestrel's own floor of 240 - kept all permits for over an hour, and every real share was refused. So the route
        // asks Kestrel for MinimumBytesPerSecond (CollectionEndpoints) and the read gives up at `deadline` whatever comes: holding
        // every permit then takes many connections - households, an IPv6 /56 each - SENDING that much, all the time. A capture is
        // some tens of KB, so a real upload is done in a second or two. The rate is low on purpose (a fourth review the same day:
        // at 16 KiB/s, an average Kestrel checks after its grace, a weak mobile upload failed on every pinout drawing of 300 KB).
        // ###########################################################################################
        public const int MinimumBytesPerSecond = 4 * 1024;

        public static readonly TimeSpan BodyDeadline = TimeSpan.FromMinutes(5);

        // The body whole - into ONE buffer of the length it declares (the route's limit holds that to a capture's size), else
        // copied as it comes - or null when it did not arrive by `deadline`. Cancelled by the request (`cancellationToken`), it
        // throws as any read does.
        public static async Task<byte[]?> ReadBodyAsync(Stream body, long? declaredLength, long mostBytes, TimeSpan deadline, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(body);

            using var limit = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            limit.CancelAfter(deadline);

            try
            {
                if (declaredLength is long declared and > 0 && declared <= mostBytes)
                {
                    byte[] bytes = new byte[declared];
                    await body.ReadExactlyAsync(bytes, limit.Token);

                    return bytes;
                }

                using var copy = new MemoryStream();
                await body.CopyToAsync(copy, limit.Token);

                return copy.ToArray();
            }
            catch (OperationCanceledException) when (limit.IsCancellationRequested && !cancellationToken.IsCancellationRequested)
            {
                return null;
            }
        }

        // A permit, to dispose once the body is read and dealt with - or none and why, when the request is to be refused now:
        // its connection's own in use (ConnectionBusy), or everybody's for longer than `wait` (Busy).
        public async Task<Entry> EnterAsync(string connection, CancellationToken cancellationToken)
        {
            ArgumentNullException.ThrowIfNull(connection);

            lock (this.thisLock)
            {
                int already = this.thisByConnection.GetValueOrDefault(connection);

                if (already >= perConnection)
                    return new Entry(null, CollectionUploadGate.ConnectionBusy);

                this.thisByConnection[connection] = already + 1;
            }

            bool entered = false;

            try
            {
                entered = await this.thisTotal.WaitAsync(wait, cancellationToken);
            }
            finally
            {
                if (!entered)
                    this.LetGoOf(connection);
            }

            return entered ? new Entry(new Permit(this, connection), null) : new Entry(null, CollectionUploadGate.Busy);
        }

        // What EnterAsync came to - disposed, it lets go of the permit it holds, if any.
        public sealed record Entry(IDisposable? Permit, string? Refusal) : IDisposable
        {
            public bool IsEntered => this.Permit is not null;

            public void Dispose() => this.Permit?.Dispose();
        }

        // How many bodies one connection is reading now - for the tests.
        public int ReadingFrom(string connection)
        {
            lock (this.thisLock)
                return this.thisByConnection.GetValueOrDefault(connection);
        }

        private void LetGoOf(string connection)
        {
            lock (this.thisLock)
            {
                if (this.thisByConnection.GetValueOrDefault(connection) <= 1)
                    this.thisByConnection.Remove(connection);
                else
                    this.thisByConnection[connection]--;
            }
        }

        private sealed class Permit(CollectionUploadGate gate, string connection) : IDisposable
        {
            private int thisDisposed;

            public void Dispose()
            {
                if (Interlocked.Exchange(ref this.thisDisposed, 1) != 0)
                    return;

                gate.thisTotal.Release();
                gate.LetGoOf(connection);
            }
        }
    }
}
