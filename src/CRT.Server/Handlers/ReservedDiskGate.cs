namespace CRT.Server.Handlers
{
    // ###########################################################################################
    // *** SO MANY OF A ROUTE'S WRITES TO THE DISK AT ONCE, AND THE BYTES THEY MAY STILL WRITE HELD AGAINST ITS RESERVE (code
    // review, 2026-12-07 - Security). *** "Download all" on a collection's page writes its whole ZIP into a buffer that spills
    // into the service's temporary folder, and a feedback writes its zip beside the saved feedback before unpacking it. Each
    // asked for room ALONE, as if nothing else were writing - and nothing bounded how many ran at once - so enough anonymous
    // requests at once, read or sent slowly to keep them alive, each passed the check and together filled the disk the data
    // trees and the database share. So a route's write holds a place here while it runs: at most `total` at once from
    // everybody, at most `perConnection` from one internet connection (CollectionFlows.ConnectionOf), and only while the free
    // space less every byte the others may still write, and this one's, keeps the reserve (ServerOptions.MinimumFreeDiskBytes).
    // A refusal is at once, never queued: the caller answers it in words. An unknown free space is room, as everywhere a probe
    // error must not refuse everybody - the other limits still hold. One gate per route, kept for the service's life.
    // ###########################################################################################
    public sealed class ReservedDiskGate(int total, int perConnection)
    {
        private readonly Dictionary<string, int> thisByConnection = new(StringComparer.Ordinal);

        private readonly Lock thisLock = new();

        private int thisRunning;

        private long thisReserved;

        // A place, to dispose once the write is done - or none and why.
        public Entry TryEnter(string connection, long bytes, long? freeBytes, long minimumFreeBytes)
        {
            ArgumentNullException.ThrowIfNull(connection);

            long reserving = Math.Max(0, bytes);

            lock (this.thisLock)
            {
                int already = this.thisByConnection.GetValueOrDefault(connection);

                if (already >= perConnection)
                    return new Entry(null, GateRefusal.ConnectionBusy);

                if (this.thisRunning >= total)
                    return new Entry(null, GateRefusal.Busy);

                if (freeBytes is long free && free - this.thisReserved - reserving < minimumFreeBytes)
                    return new Entry(null, GateRefusal.NoRoom);

                this.thisByConnection[connection] = already + 1;
                this.thisRunning++;
                this.thisReserved += reserving;
            }

            return new Entry(new Permit(this, connection, reserving), GateRefusal.None);
        }

        // What the writes running now may still write, all together - for the tests.
        public long ReservedBytes
        {
            get
            {
                lock (this.thisLock)
                    return this.thisReserved;
            }
        }

        // What TryEnter came to - disposed, it lets go of the place it holds, if any.
        public sealed record Entry(IDisposable? Permit, GateRefusal Refusal) : IDisposable
        {
            public bool IsEntered => this.Permit is not null;

            // See ReservedDiskGate.TryReserveInstead; false for a refusal, which holds nothing to trade.
            public bool TryReserveInstead(long bytes, long? freeBytes, long minimumFreeBytes) =>
                this.Permit is Permit permit && permit.Gate.TryReserveInstead(permit, bytes, freeBytes, minimumFreeBytes);

            public void Dispose() => this.Permit?.Dispose();
        }

        // ###########################################################################################
        // *** A WRITE GOING ON TO WRITE MORE TRADES WHAT IT HOLDS FOR IT (code review, 2026-12-07). *** A feedback's zip, once
        // arrived, is on the disk, and its unpack may write up to 2 GB more (FeedbackFlow.MaxSavedBytes): asked against the free
        // space alone, the unpack ignored the uploads still arriving, and they ignored the unpack. Now the place holds the
        // unpack's bytes in place of the zip's - which the free space already shows - asked against every other write's, and
        // counted by every write after it. False, and nothing changed, when the disk has not that room, or the place was let go.
        // ###########################################################################################
        private bool TryReserveInstead(Permit permit, long bytes, long? freeBytes, long minimumFreeBytes)
        {
            long reserving = Math.Max(0, bytes);

            lock (this.thisLock)
            {
                if (permit.IsLetGo)
                    return false;

                long others = this.thisReserved - permit.Reserved;

                if (freeBytes is long free && free - others - reserving < minimumFreeBytes)
                    return false;

                this.thisReserved = others + reserving;
                permit.Reserved = reserving;
            }

            return true;
        }

        private void LetGoOf(Permit permit, string connection)
        {
            lock (this.thisLock)
            {
                if (this.thisByConnection.GetValueOrDefault(connection) <= 1)
                    this.thisByConnection.Remove(connection);
                else
                    this.thisByConnection[connection]--;

                this.thisRunning--;
                this.thisReserved -= permit.Reserved;
                permit.Reserved = 0;
                permit.IsLetGo = true;
            }
        }

        // What it holds - Reserved and IsLetGo - is read and changed under the gate's lock alone.
        private sealed class Permit(ReservedDiskGate gate, string connection, long reserved) : IDisposable
        {
            private int thisDisposed;

            public ReservedDiskGate Gate => gate;

            public long Reserved { get; set; } = reserved;

            public bool IsLetGo { get; set; }

            public void Dispose()
            {
                if (Interlocked.Exchange(ref this.thisDisposed, 1) != 0)
                    return;

                gate.LetGoOf(this, connection);
            }
        }
    }

    // Why ReservedDiskGate.TryEnter gave no place: everybody's in use, the connection's own in use, or no room on the disk.
    public enum GateRefusal
    {
        None,
        Busy,
        ConnectionBusy,
        NoRoom,
    }
}
