using CRT.Server.Handlers;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // ReservedDiskGate (code review, 2026-12-07 - Security): how many of a route's writes to the disk run at once, and the bytes
    // they may still write held against the disk's reserve. "Download all" on a collection's page buffered its whole ZIP in the
    // service's temporary folder, and feedback writes its zip beside the saved feedback before unpacking it - each asked for
    // room alone, as if nothing else were writing, so enough at once from anybody filled the disk the data trees share.
    // ###########################################################################################
    public sealed class ReservedDiskGateTests
    {
        private const long Reserve = 1_000;

        // So many at once from everybody, and no more - the next refused at once, never queued.
        [Fact]
        public void So_many_run_at_once_and_the_next_is_refused_until_one_ends()
        {
            var gate = new ReservedDiskGate(total: 2, perConnection: 1);

            using ReservedDiskGate.Entry first = gate.TryEnter("192.0.2.1", 10, 1_000_000, Reserve);
            ReservedDiskGate.Entry second = gate.TryEnter("192.0.2.2", 10, 1_000_000, Reserve);
            ReservedDiskGate.Entry third = gate.TryEnter("192.0.2.3", 10, 1_000_000, Reserve);

            Assert.True(first.IsEntered);
            Assert.True(second.IsEntered);
            Assert.False(third.IsEntered);
            Assert.Equal(GateRefusal.Busy, third.Refusal);

            second.Dispose();

            using ReservedDiskGate.Entry again = gate.TryEnter("192.0.2.3", 10, 1_000_000, Reserve);
            Assert.True(again.IsEntered);
        }

        // One connection's own share, said as its own - never as the server being busy.
        [Fact]
        public void One_connection_gets_its_own_share_and_is_told_so()
        {
            var gate = new ReservedDiskGate(total: 4, perConnection: 1);

            using ReservedDiskGate.Entry first = gate.TryEnter("2001:db8:1::/56", 10, 1_000_000, Reserve);
            ReservedDiskGate.Entry second = gate.TryEnter("2001:db8:1::/56", 10, 1_000_000, Reserve);
            using ReservedDiskGate.Entry other = gate.TryEnter("192.0.2.9", 10, 1_000_000, Reserve);

            Assert.True(first.IsEntered);
            Assert.Equal(GateRefusal.ConnectionBusy, second.Refusal);
            Assert.True(other.IsEntered);
        }

        // ###########################################################################################
        // *** WHAT THE OTHERS MAY STILL WRITE COUNTS AGAINST THE ROOM (the finding itself). *** Each asked on its own, two writes
        // that fit one at a time both passed, and together took the disk under its reserve. The bytes reserved go as the
        // write ends; an unknown free space is room, as everywhere else a probe error must not refuse everybody.
        // ###########################################################################################
        [Fact]
        public void The_bytes_others_may_still_write_count_against_the_reserve()
        {
            var gate = new ReservedDiskGate(total: 4, perConnection: 1);
            const long free = Reserve + 600;

            ReservedDiskGate.Entry first = gate.TryEnter("192.0.2.1", 400, free, Reserve);
            ReservedDiskGate.Entry second = gate.TryEnter("192.0.2.2", 400, free, Reserve);

            Assert.True(first.IsEntered);
            Assert.Equal(400, gate.ReservedBytes);
            Assert.Equal(GateRefusal.NoRoom, second.Refusal);

            first.Dispose();
            first.Dispose();

            Assert.Equal(0, gate.ReservedBytes);
            using ReservedDiskGate.Entry afterwards = gate.TryEnter("192.0.2.2", 400, free, Reserve);
            Assert.True(afterwards.IsEntered);

            using ReservedDiskGate.Entry unknown = gate.TryEnter("192.0.2.3", long.MaxValue / 4, null, Reserve);
            Assert.True(unknown.IsEntered);
        }

        // A refusal holds nothing: neither a place nor bytes.
        [Fact]
        public void A_refused_write_holds_no_place_and_no_bytes()
        {
            var gate = new ReservedDiskGate(total: 1, perConnection: 1);

            ReservedDiskGate.Entry noRoom = gate.TryEnter("192.0.2.1", 5_000, Reserve + 10, Reserve);

            Assert.Equal(GateRefusal.NoRoom, noRoom.Refusal);
            Assert.Equal(0, gate.ReservedBytes);

            using ReservedDiskGate.Entry next = gate.TryEnter("192.0.2.1", 5, Reserve + 10, Reserve);
            Assert.True(next.IsEntered);
        }

        // ###########################################################################################
        // *** A WRITE GOING ON TO WRITE MORE TRADES WHAT IT HOLDS FOR IT (code review, 2026-12-07). *** A feedback's zip, once
        // arrived, is on the disk, and its unpack writes up to 2 GB more: the unpack was asked against the free space alone, the
        // uploads still arriving ignored, and they ignored the unpack. Its place now holds the unpack's bytes in place of the
        // zip's (which the free space already shows) - asked against every other write's, and seen by every write after it.
        // ###########################################################################################
        [Fact]
        public void A_write_trades_its_reservation_for_the_next_against_the_others_and_they_see_it()
        {
            var gate = new ReservedDiskGate(total: 4, perConnection: 2);
            const long free = Reserve + 1_000;

            using ReservedDiskGate.Entry upload = gate.TryEnter("192.0.2.1", 300, free, Reserve);
            using ReservedDiskGate.Entry other = gate.TryEnter("192.0.2.2", 400, free, Reserve);

            // The upload's 300 bytes have arrived - the disk has 300 less - and the other's 400 may still come: 300 is all
            // the unpack may write.
            const long afterTheZip = free - 300;

            Assert.False(upload.TryReserveInstead(301, afterTheZip, Reserve));
            Assert.Equal(700, gate.ReservedBytes);

            // 250 it may: held in place of the zip's 300, and a write arriving now finds 50 bytes left.
            Assert.True(upload.TryReserveInstead(250, afterTheZip, Reserve));
            Assert.Equal(650, gate.ReservedBytes);
            Assert.Equal(GateRefusal.NoRoom, gate.TryEnter("192.0.2.3", 51, afterTheZip, Reserve).Refusal);

            upload.Dispose();
            Assert.Equal(400, gate.ReservedBytes);

            // A refusal holds no place, so it has nothing to trade.
            Assert.False(gate.TryEnter("192.0.2.4", long.MaxValue / 4, afterTheZip, Reserve).TryReserveInstead(1, afterTheZip, Reserve));
        }
    }
}
