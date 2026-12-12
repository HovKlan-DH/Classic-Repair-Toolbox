using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace CRT.Server.Handlers.Usage
{
    // ###########################################################################################
    // WHICH SENDERS' CHECK-INS WERE COUNTED TODAY - so a sender's repeats count once a day (owner
    // decision, 2026-12-12: option C, "remove the IP address from the 'ping home' feature").
    //
    // crt_update keeps no address since then, so a row says only that SOME installation checked in.
    // CRT 4.1 checks in at most once a day; every CRT before it does at every launch, and stored as
    // rows those would count each launch as an installation. So a check-in is counted once a day per
    // SENDER - its internet connection and the SETUP it says it is (version, operating system, CPU) -
    // and its repeats that day are answered and not stored. Two installations behind one connection
    // that say the same of themselves count as one, as they did while every chart counted distinct
    // addresses.
    //
    // *** THE CONNECTION IS A HOUSEHOLD'S: AN IPv4 ADDRESS, OR AN IPv6 ADDRESS'S /56 *** (code reviews,
    // 2026-12-12, Security; OscilloscopeModelFlows.ConnectionOf with Ipv6NetworkBits, the width the
    // collections count a household by). A home holds a whole /64 at least, and is given a /56, so counted
    // by the IPv6 address a sender took a new one for every check-in and was never the same connection
    // twice - and a phone's own addresses change by themselves during a day, which would count one
    // installation several times. The site has no AAAA record, but Apache listens on every address the box
    // has, so an IPv6 sender is never ruled out.
    //
    // *** AT MOST MostSetupsPerConnection SETUPS FROM ONE CONNECTION A DAY (code review, 2026-12-12,
    // Security). *** What a check-in says of itself is the sender's to choose, so with the setup alone
    // telling senders apart one connection could store a row - an "installation" on every chart - for
    // each version or operating system it made up, up to the rate limit's 60 an hour. While every
    // chart counted distinct addresses one address was one installation a day; now it is at most a
    // household's few machines, and a check-in past them is answered and not stored, as a repeat is.
    //
    // *** IN MEMORY ONLY, AND NEVER AS AN ADDRESS. *** What is kept is a keyed hash of the sender and
    // of its connection (HMAC-SHA256 under a key made as the service starts and never written
    // anywhere, its first 8 bytes), and it is forgotten as the day changes - so nothing of it outlives
    // the day or the process, and nothing in it can be turned back into an address, a memory dump
    // included. Two senders sharing those 8 bytes - one chance in some 10^9 at the limit - count as
    // one. A restart forgets the day: a sender checking in again after one counts twice that day,
    // which costs a double count (below).
    //
    // *** FULL, IT COUNTS NOBODY NEW RATHER THAN FORGET (code reviews, 2026-12-12, Security). *** Past
    // MostRemembered senders in one day a new sender is answered and not stored - emptied instead, as
    // it was, every connection had its few setups again the same day, which reopened what the limit
    // above shuts. Real days have 15-30 senders (2026); reaching it takes some 17,000 connections, and
    // that day's real check-ins are then lost from the statistics - so it is said in the journal, once a
    // day, to be noticed.
    //
    // *** A RESTART COUNTS AN OLDER CRT TWICE THAT DAY. *** The memory is the process's, so after a restart
    // - every automatic update is one - a CRT before 4.1 launched again the same day is a new sender and a
    // second row, which every chart counts as a second installation (CRT 4.1 checks in once a day itself,
    // so never). Accepted: kept on disk, the day's hashes would need their key beside them, and with the
    // key every IPv4 address can be tried against them in minutes - an address list by another name.
    //
    // The DAY is the server's local day, handed in - the day crt_update's createDateTime (the
    // database's NOW(), on the same box) and every Fun facts chart's DATE() put a row on. It only
    // moves FORWARD (code review, 2026-12-12): a check-in whose day was read just before midnight and
    // that reaches the lock after one of the new day is counted in the new day - the day its row is
    // stored on - and never takes the remembered day back, which forgot the new day's senders. The
    // day it was counted in is handed back, and is the day a Forget names.
    // ###########################################################################################
    public sealed class CheckInsCountedToday
    {
        // Over a thousand times the 15-30 senders a day CRT has (2026). At the limit: the senders' set
        // 16 bytes an entry, the connections' dictionary 24, each with room for at most twice its entries
        // and 4 bytes of bucket a place - 2.0 MB and 2.8 MB, some 5 MB at most.
        public const int MostRemembered = 50_000;

        // A household's machines behind one connection - see the header.
        public const int MostSetupsPerConnection = 3;

        // How wide an IPv6 network counts as one connection - a household's, as the collections count it.
        public const int Ipv6NetworkBits = 56;

        private readonly byte[] thisKey = RandomNumberGenerator.GetBytes(32);

        private readonly Lock thisGate = new();

        // The senders counted today, and how many of them each connection is.
        private readonly HashSet<ulong> thisCounted = [];
        private readonly Dictionary<ulong, int> thisSetupsOfConnection = [];

        private DateOnly thisDay;

        // The day the memory was found full and that was said - see the header.
        private DateOnly thisSaidFullOn;

        private readonly ILogger? thisLogger;

        public CheckInsCountedToday()
            : this(null)
        {
        }

        // The service's: the journal is told when the memory is full.
        public CheckInsCountedToday(ILogger<CheckInsCountedToday>? logger)
        {
            this.thisLogger = logger;
        }

        // ###########################################################################################
        // True the first time a sender - `connection` (OscilloscopeModelFlows.ConnectionOf) saying it is
        // `setup` - checks in on `today`, while its connection has fewer than MostSetupsPerConnection
        // senders counted that day and the day fewer than MostRemembered; it is then remembered as
        // counted. `countedOn` is the day it was counted in - `today`, or the day already begun.
        // ###########################################################################################
        public bool TryCount(string connection, string setup, DateOnly today, out DateOnly countedOn)
        {
            ArgumentNullException.ThrowIfNull(connection);
            ArgumentNullException.ThrowIfNull(setup);

            ulong connectionKey = this.KeyOf("connection\n" + connection);
            ulong senderKey = this.KeyOf("sender\n" + connection + "\n" + setup);

            bool isCounted = false;
            bool sayFull = false;

            lock (this.thisGate)
            {
                if (today > this.thisDay)
                {
                    this.thisCounted.Clear();
                    this.thisSetupsOfConnection.Clear();
                    this.thisDay = today;
                }

                countedOn = this.thisDay;

                if (this.thisCounted.Contains(senderKey))
                    return false;

                if (this.thisCounted.Count >= CheckInsCountedToday.MostRemembered)
                {
                    sayFull = this.thisSaidFullOn != this.thisDay;
                    this.thisSaidFullOn = this.thisDay;
                }
                else
                {
                    this.thisSetupsOfConnection.TryGetValue(connectionKey, out int setups);

                    if (setups < CheckInsCountedToday.MostSetupsPerConnection)
                    {
                        this.thisCounted.Add(senderKey);
                        this.thisSetupsOfConnection[connectionKey] = setups + 1;
                        isCounted = true;
                    }
                }
            }

            if (sayFull)
            {
                this.thisLogger?.LogWarning(
                    "{Senders} senders have checked in today, the most remembered in a day - a check-in from a new sender is answered and not stored until the server's day changes. Real days have tens, so this is most likely somebody sending check-ins from many internet connections.",
                    CheckInsCountedToday.MostRemembered);
            }

            return isCounted;
        }

        // A check-in counted but never stored (the database refused it): its sender's next check-in
        // that day is counted after all. `countedOn` is the day TryCount said it was counted in.
        public void Forget(string connection, string setup, DateOnly countedOn)
        {
            ArgumentNullException.ThrowIfNull(connection);
            ArgumentNullException.ThrowIfNull(setup);

            ulong connectionKey = this.KeyOf("connection\n" + connection);
            ulong senderKey = this.KeyOf("sender\n" + connection + "\n" + setup);

            lock (this.thisGate)
            {
                if (countedOn != this.thisDay || !this.thisCounted.Remove(senderKey))
                    return;

                if (this.thisSetupsOfConnection.TryGetValue(connectionKey, out int setups) && setups > 1)
                    this.thisSetupsOfConnection[connectionKey] = setups - 1;
                else
                    this.thisSetupsOfConnection.Remove(connectionKey);
            }
        }

        // How many senders are remembered now - for the tests.
        internal int Remembered
        {
            get
            {
                lock (this.thisGate)
                    return this.thisCounted.Count;
            }
        }

        private ulong KeyOf(string text) =>
            BinaryPrimitives.ReadUInt64LittleEndian(HMACSHA256.HashData(this.thisKey, Encoding.UTF8.GetBytes(text)));
    }
}
