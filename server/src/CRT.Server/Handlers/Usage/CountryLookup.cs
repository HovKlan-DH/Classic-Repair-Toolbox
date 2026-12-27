using System.Net;
using System.Net.Sockets;
using CRT.Server.Configuration;

namespace CRT.Server.Handlers.Usage
{
    // A country, as a board view stores it: "DK", "Denmark".
    public sealed record CountryAnswer(string Code, string Name);

    // ###########################################################################################
    // Which country an address is in - the seam BoardViewFlows and CheckInFlow are tested through.
    // ###########################################################################################
    public interface ICountryLookup
    {
        // Null when it cannot be told: a private address, no answer, or an answer that is not one.
        Task<CountryAnswer?> LookupAsync(IPAddress? address, CancellationToken cancellationToken = default);

        // The country of the SERVER itself - which is where a sender on its own network is too
        // (ServerOptions.CountLocalNetworkBoardViews). Null when it cannot be told.
        Task<CountryAnswer?> LookupOwnAsync(CancellationToken cancellationToken = default);
    }

    // ###########################################################################################
    // The list of countries the lookup reads - the seam CountryTableLookup is tested through.
    // MySqlCountryTable is the real one: DB-IP's "IP to Country Lite" list, its IPv4 part, which
    // dennis.dk's cron job loads into helligsoe.ip_country every month (on the 2nd - DB-IP publishes a
    // new list on the 1st).
    // ###########################################################################################
    public interface ICountryTable
    {
        // The range with the highest first address at or below `address` (an IPv4 address as a
        // number, INET_ATON's), or null when there is none.
        Task<CountryRange?> RangeAtAsync(uint address, CancellationToken cancellationToken = default);

        // The name the list gives a country code ("DK" -> "Denmark"), or null when no range has it.
        Task<string?> NameOfAsync(string code, CancellationToken cancellationToken = default);
    }

    // One range of the list: its first and last address, the country's code and English name.
    public sealed record CountryRange(uint From, uint To, string Code, string Name);

    // ###########################################################################################
    // THE COUNTRY OF A BOARD VIEW'S OR A LAUNCH CHECK-IN'S SENDER, FROM A LIST ON THIS SERVER
    // (owner decision, 2026-12-12: option C - "I think I already am storing a local country database
    // for CRT, so please investigate that before building that again"). Until then every sender's
    // address went to ip-api.com, over plain HTTP; now it never leaves the box. The list is the one
    // dennis.dk already keeps for any site on the server - DB-IP's "IP to Country Lite"
    // (https://db-ip.com, CC BY 4.0: a page showing countries credits DB-IP), loaded into
    // helligsoe.ip_country by /mydir/http/dennis.dk/cron/ipcountry_getData.php, whose country names
    // were made to match ip-api.com's (dennis.dk's include/country_names.php), so the Fun facts maps
    // name countries as before.
    //
    // *** THIS CLASS NEVER STORES THE ADDRESS, NOR KEEPS IT. *** It is turned into a number for one
    // query and forgotten; only the country reaches a row. IPv4 only, as the list is: the site has
    // no IPv6 address (no AAAA record, checked 2026-12-12), so every sender arrives with IPv4 - an
    // IPv6 one would get no country, never a wrong one. "ZZ" (no country) is no country.
    //
    // The server's own country (LookupOwnAsync, for views from its own network) cannot be asked of
    // an address - the server does not know its public one - so it is a setting,
    // ServerOptions.ServerCountryCode, its name from the list; not set, such views have none.
    //
    // A lookup that fails costs the COUNTRY, never the view or the check-in: stored with none.
    // *** A FAILED LOOKUP PAUSES LOOKING UP, FOR EVERY ADDRESS (code review, 2026-09-29, kept). ***
    // A table that cannot be read (no grant, the database down) is said once and left alone for
    // FailureBackoff, so a stream of requests does not each wait for it and fill the journal. A
    // lookup cancelled because the SENDER went away says nothing about the table, and pauses nothing.
    // ###########################################################################################
    public sealed class CountryTableLookup : ICountryLookup
    {
        // How long lookups are skipped after one fails - see the header.
        public static readonly TimeSpan FailureBackoff = TimeSpan.FromMinutes(5);

        // The column a country's name goes into holds 50 characters.
        public const int NameLength = 50;

        private readonly ICountryTable thisTable;
        private readonly string? thisOwnCode;
        private readonly ILogger thisLogger;
        private readonly TimeProvider thisTime;

        // Until when lookups are skipped after a failure (ticks, so it can be read and written from
        // many requests at once without a lock). Zero: not paused.
        private long thisPausedUntilTicks;

        // The server's own country, once found - it does not change while the service runs.
        private CountryAnswer? thisOwn;

        // 1 once the server's own country is known to be beyond finding while the service runs - the setting
        // not set, not a code, or a code the list does not have - and that was said (see LookupOwnAsync).
        private int thisOwnUnknown;

        public CountryTableLookup(ICountryTable table, ServerOptions options, ILogger<CountryTableLookup> logger)
            : this(table, options?.ServerCountryCode, logger, TimeProvider.System)
        {
        }

        // The test seam: a list in memory and a clock the test moves. Internal, so dependency
        // injection only ever sees the constructor above.
        internal CountryTableLookup(ICountryTable table, string? ownCode, ILogger logger, TimeProvider time)
        {
            ArgumentNullException.ThrowIfNull(table);
            ArgumentNullException.ThrowIfNull(logger);
            ArgumentNullException.ThrowIfNull(time);

            this.thisTable = table;
            this.thisOwnCode = ownCode;
            this.thisLogger = logger;
            this.thisTime = time;
        }

        public async Task<CountryAnswer?> LookupAsync(IPAddress? address, CancellationToken cancellationToken = default)
        {
            IPAddress? looked = SenderAddress.PublicOrNull(address);

            if (looked is null || looked.AddressFamily != AddressFamily.InterNetwork)
                return null;

            uint number = CountryTableLookup.NumberOf(looked);

            (_, CountryRange? range) = await this.AskAsync(table => table.RangeAtAsync(number, cancellationToken), cancellationToken);

            return CountryTableLookup.CountryOf(range, number);
        }

        // ###########################################################################################
        // *** A SERVER COUNTRY THAT CANNOT BE FOUND IS SAID ONCE, AND NOT ASKED AGAIN (code review,
        // 2026-12-12). *** The setting is read as the service starts, so one not set, not a code, or a
        // code the list does not have stays so until a restart: it is said once in the journal - the
        // views from the server's own network otherwise lost their country with nothing saying why -
        // and the list, which has no index on the code, is not scanned again at every batch. A list
        // that could not be read says nothing of the code, and is asked again next time.
        // ###########################################################################################
        public async Task<CountryAnswer?> LookupOwnAsync(CancellationToken cancellationToken = default)
        {
            if (this.thisOwn is not null)
                return this.thisOwn;

            if (Volatile.Read(ref this.thisOwnUnknown) != 0)
                return null;

            string? code = CountryTableLookup.CodeOf(this.thisOwnCode);

            if (code is null)
            {
                this.SayOwnUnknown(
                    "ServerCountryCode is not set to a two-letter country code - board views from this server's own network are stored with no country until it is set and the service restarted.");
                return null;
            }

            (bool answered, string? name) = await this.AskAsync(table => table.NameOfAsync(code, cancellationToken), cancellationToken);

            if (!answered)
                return null;

            if (string.IsNullOrWhiteSpace(name))
            {
                this.SayOwnUnknown(
                    $"ServerCountryCode \"{code}\" is not a country in {MySqlCountryTable.Table} - board views from this server's own network are stored with no country until it is corrected and the service restarted.");
                return null;
            }

            this.thisOwn = new CountryAnswer(code, CountryTableLookup.Clip(name));
            return this.thisOwn;
        }

        private void SayOwnUnknown(string words)
        {
            if (Interlocked.Exchange(ref this.thisOwnUnknown, 1) == 0)
                this.thisLogger.LogWarning("{Words}", words);
        }

        // ###########################################################################################
        // One question to the list: whether it answered, and what - not answered while paused or when it
        // fails (see the header).
        // ###########################################################################################
        private async Task<(bool Answered, T? Value)> AskAsync<T>(Func<ICountryTable, Task<T?>> ask, CancellationToken cancellationToken)
        {
            DateTimeOffset now = this.thisTime.GetUtcNow();

            if (now.UtcTicks < Interlocked.Read(ref this.thisPausedUntilTicks))
                return (false, default);

            try
            {
                return (true, await ask(this.thisTable));
            }
            catch (Exception) when (cancellationToken.IsCancellationRequested)
            {
                // The sender went away: that says nothing about the list, whatever the database answered the cancelling with -
                // a MySqlException as readily as an OperationCanceledException (code review, 2026-12-12: only the second was
                // taken as the sender's, so a sender hanging up mid-query could pause every lookup for five minutes).
                return (false, default);
            }
            catch (Exception ex)
            {
                Interlocked.Exchange(ref this.thisPausedUntilTicks, (now + CountryTableLookup.FailureBackoff).UtcTicks);

                // Said once per failure, without the address - it is not to be written anywhere, the
                // journal included.
                this.thisLogger.LogWarning(
                    "Looking up a sender's country in {Table} failed: {Reason} - stored without a country, and no lookups for {Minutes} minutes.",
                    MySqlCountryTable.Table, ex.Message, CountryTableLookup.FailureBackoff.TotalMinutes);

                return (false, default);
            }
        }

        // An IPv4 address as the list's number - INET_ATON's: the first byte the highest.
        public static uint NumberOf(IPAddress address)
        {
            ArgumentNullException.ThrowIfNull(address);

            byte[] bytes = address.MapToIPv4().GetAddressBytes();

            return ((uint)bytes[0] << 24) | ((uint)bytes[1] << 16) | ((uint)bytes[2] << 8) | bytes[3];
        }

        // ###########################################################################################
        // The country a range gives an address: none when there is no range, the address is past its
        // end (the list has a gap there), the code is not two capital letters, or it is "ZZ" - the
        // list's "no country" (private networks and the like). The code in capitals, the name cut to
        // its column.
        // ###########################################################################################
        public static CountryAnswer? CountryOf(CountryRange? range, uint address)
        {
            if (range is null || address < range.From || address > range.To)
                return null;

            string? code = CountryTableLookup.CodeOf(range.Code);

            if (code is null || string.IsNullOrWhiteSpace(range.Name))
                return null;

            return new CountryAnswer(code, CountryTableLookup.Clip(range.Name));
        }

        // A country code as the list writes them - two letters, in capitals - or null for anything
        // else, "ZZ" included.
        public static string? CodeOf(string? code)
        {
            string? trimmed = code?.Trim().ToUpperInvariant();

            if (trimmed is null || trimmed.Length != 2 || !trimmed.All(character => character is >= 'A' and <= 'Z') || trimmed == "ZZ")
                return null;

            return trimmed;
        }

        private static string Clip(string name)
        {
            string trimmed = name.Trim();

            return trimmed.Length > CountryTableLookup.NameLength ? trimmed[..CountryTableLookup.NameLength].TrimEnd() : trimmed;
        }
    }

    // ###########################################################################################
    // A SENDER'S ADDRESS - PUBLIC, OR FROM A LOCAL NETWORK.
    //
    // A local or private address places nobody, so it is never looked up. Behind Apache, a real CRT
    // user always arrives with their public address, so a private one is the server's own network -
    // the project owner's machines. The launch check-in has always left those out (nothing was ever
    // stored for "192.168.*", CheckInFlow stores nothing for any of these, and every Fun facts query
    // filters them). Board views store them
    // only while ServerOptions.CountLocalNetworkBoardViews is on (owner request, 2026-09-27: "For now
    // I would like my own home usage also to count"), marked, with the country of the server itself
    // (ICountryLookup.LookupOwnAsync) - BoardViewFlows.
    // ###########################################################################################
    public static class SenderAddress
    {
        // ###########################################################################################
        // The address to look up, or null for one no list of countries can place: loopback, private
        // ranges (10/8, 172.16/12, 192.168/16), link-local, carrier-grade NAT (100.64/10), IPv6
        // unique-local and link-local. An IPv4 address carried in IPv6 is looked up as IPv4.
        // ###########################################################################################
        public static IPAddress? PublicOrNull(IPAddress? address)
        {
            if (address is null)
                return null;

            if (address.IsIPv4MappedToIPv6)
                address = address.MapToIPv4();

            if (IPAddress.IsLoopback(address) || address.Equals(IPAddress.Any) || address.Equals(IPAddress.IPv6Any))
                return null;

            if (address.AddressFamily == AddressFamily.InterNetwork)
            {
                byte[] bytes = address.GetAddressBytes();

                bool isPrivate =
                    bytes[0] == 10 ||
                    (bytes[0] == 172 && bytes[1] >= 16 && bytes[1] <= 31) ||
                    (bytes[0] == 192 && bytes[1] == 168) ||
                    (bytes[0] == 169 && bytes[1] == 254) ||
                    (bytes[0] == 100 && bytes[1] >= 64 && bytes[1] <= 127) ||
                    bytes[0] == 0 ||
                    bytes[0] >= 224;

                return isPrivate ? null : address;
            }

            if (address.AddressFamily == AddressFamily.InterNetworkV6)
            {
                byte first = address.GetAddressBytes()[0];

                bool isLocal = address.IsIPv6LinkLocal || address.IsIPv6SiteLocal || address.IsIPv6Multicast || (first & 0xFE) == 0xFC;

                return isLocal ? null : address;
            }

            return null;
        }

    }
}
