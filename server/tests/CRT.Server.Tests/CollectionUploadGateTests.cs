using CRT.Server.Handlers.Collections;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // How many captures' bodies the upload route reads at once (CollectionUploadGate; code review, 2026-11-28, Security): since
    // server 17.0.0 anybody makes a collection's key, so the key no longer guards the memory a body takes.
    // ###########################################################################################
    public sealed class CollectionUploadGateTests
    {
        // One connection reads two at once - CRT sends its captures one by one - and a third is refused AT ONCE, never queued, in
        // words of its own: its connection is busy, not the server (code review, 2026-11-28).
        [Fact]
        public async Task One_connection_reads_so_many_bodies_at_once_and_is_refused_the_next()
        {
            var gate = new CollectionUploadGate(total: 16, perConnection: 2, wait: TimeSpan.FromSeconds(30));

            using CollectionUploadGate.Entry first = await gate.EnterAsync("198.51.100.7", CancellationToken.None);
            CollectionUploadGate.Entry second = await gate.EnterAsync("198.51.100.7", CancellationToken.None);
            CollectionUploadGate.Entry third = await gate.EnterAsync("198.51.100.7", CancellationToken.None);

            Assert.True(first.IsEntered);
            Assert.True(second.IsEntered);
            Assert.Equal((false, CollectionUploadGate.ConnectionBusy), (third.IsEntered, third.Refusal));

            // Another connection is not held back by it, and one done lets the next in.
            using CollectionUploadGate.Entry other = await gate.EnterAsync("203.0.113.9", CancellationToken.None);
            Assert.True(other.IsEntered);

            second.Dispose();
            second.Dispose();

            Assert.Equal(1, gate.ReadingFrom("198.51.100.7"));
            using CollectionUploadGate.Entry again = await gate.EnterAsync("198.51.100.7", CancellationToken.None);
            Assert.True(again.IsEntered);
        }

        // Everybody together reads so many; the next waits for one to finish, and is refused - the server busy - when none does in
        // time, its connection's count let go of either way.
        [Fact]
        public async Task Everybody_together_reads_so_many_bodies_at_once_and_the_next_waits_for_one()
        {
            var gate = new CollectionUploadGate(total: 2, perConnection: 2, wait: TimeSpan.FromMilliseconds(200));

            CollectionUploadGate.Entry a = await gate.EnterAsync("a", CancellationToken.None);
            using CollectionUploadGate.Entry b = await gate.EnterAsync("b", CancellationToken.None);
            CollectionUploadGate.Entry refused = await gate.EnterAsync("c", CancellationToken.None);

            Assert.Equal((false, CollectionUploadGate.Busy), (refused.IsEntered, refused.Refusal));
            Assert.Equal(0, gate.ReadingFrom("c"));

            Task<CollectionUploadGate.Entry> waiting = gate.EnterAsync("c", CancellationToken.None);
            a.Dispose();

            using CollectionUploadGate.Entry c = await waiting;
            Assert.True(c.IsEntered);
        }

        // *** A BODY THAT TRICKLES IS GIVEN UP AT THE DEADLINE (third code review, 2026-11-28, Security) *** - a permit held while
        // it came held it for as long as the sender liked. One that comes whole is read, with its length declared or not.
        [Fact]
        public async Task A_body_is_read_whole_and_one_that_trickles_is_given_up_at_its_deadline()
        {
            byte[] capture = Enumerable.Range(0, 5000).Select(i => (byte)i).ToArray();

            Assert.Equal(capture, await CollectionUploadGate.ReadBodyAsync(new MemoryStream(capture), capture.Length, 10_000, TimeSpan.FromSeconds(5), CancellationToken.None));
            Assert.Equal(capture, await CollectionUploadGate.ReadBodyAsync(new MemoryStream(capture), null, 10_000, TimeSpan.FromSeconds(5), CancellationToken.None));

            Assert.Null(await CollectionUploadGate.ReadBodyAsync(new TricklingStream(), 5000, 10_000, TimeSpan.FromMilliseconds(200), CancellationToken.None));
            Assert.Null(await CollectionUploadGate.ReadBodyAsync(new TricklingStream(), null, 10_000, TimeSpan.FromMilliseconds(200), CancellationToken.None));
        }

        // The request itself given up is no "too slow" - it throws, as any read does.
        [Fact]
        public async Task A_body_read_for_a_request_given_up_throws()
        {
            using var given = new CancellationTokenSource();
            await given.CancelAsync();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(
                () => CollectionUploadGate.ReadBodyAsync(new TricklingStream(), 5000, 10_000, TimeSpan.FromSeconds(5), given.Token));
        }

        // A body that sends one byte every 50 ms, for ever.
        private sealed class TricklingStream : Stream
        {
            public override bool CanRead => true;

            public override bool CanSeek => false;

            public override bool CanWrite => false;

            public override long Length => throw new NotSupportedException();

            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

            public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
            {
                await Task.Delay(50, cancellationToken);
                buffer.Span[0] = 1;

                return 1;
            }

            public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
                this.ReadAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();

            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

            public override void Flush()
            {
            }

            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

            public override void SetLength(long value) => throw new NotSupportedException();

            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        }

        // A request given up while waiting takes nothing with it.
        [Fact]
        public async Task A_request_given_up_while_waiting_holds_no_permit()
        {
            var gate = new CollectionUploadGate(total: 1, perConnection: 2, wait: TimeSpan.FromSeconds(30));

            using CollectionUploadGate.Entry held = await gate.EnterAsync("a", CancellationToken.None);
            using var given = new CancellationTokenSource();

            Task<CollectionUploadGate.Entry> waiting = gate.EnterAsync("b", given.Token);
            await given.CancelAsync();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);
            Assert.Equal(0, gate.ReadingFrom("b"));
        }
    }
}
