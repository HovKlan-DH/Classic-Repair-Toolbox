using System.Net;
using CRT.Server.Handlers.Usage;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Covers the country lookup (CountryTableLookup, since 2026-12-12 - owner decision: option C)
    // against a list in memory: which addresses are looked up (SenderAddress - only public ones), an
    // address as the list's number, which range answers for it, the server's own country from the
    // setting, and the pause after a failure. The list itself (MySqlCountryTable) is a database and
    // untested, like the other MySql* classes.
    //
    // WHY THE FIRST MATTERS: a private or local address places nobody, and behind Apache a request
    // from the server's own LAN - the project owner's machines - arrives with exactly such an
    // address. Its views take the server's OWN country instead, or are not stored at all
    // (ServerOptions.CountLocalNetworkBoardViews).
    // ###########################################################################################
    public sealed class CountryTableLookupTests
    {
        private static readonly CountryRange Denmark = new(CountryTableLookup.NumberOf(IPAddress.Parse("85.184.0.0")), CountryTableLookup.NumberOf(IPAddress.Parse("85.184.255.255")), "DK", "Denmark");

        [Theory]
        [InlineData("127.0.0.1")]
        [InlineData("10.1.2.3")]
        [InlineData("172.16.0.1")]
        [InlineData("172.31.255.255")]
        [InlineData("192.168.20.10")]
        [InlineData("169.254.1.1")]
        [InlineData("100.64.0.1")]
        [InlineData("0.0.0.0")]
        [InlineData("224.0.0.1")]
        [InlineData("::1")]
        [InlineData("fe80::1")]
        [InlineData("fd12:3456::1")]
        [InlineData("::ffff:192.168.1.5")]
        public void A_local_or_private_address_is_not_looked_up(string address)
        {
            Assert.Null(SenderAddress.PublicOrNull(IPAddress.Parse(address)));
        }

        [Theory]
        [InlineData("85.184.162.75", "85.184.162.75")]
        [InlineData("172.32.0.1", "172.32.0.1")]
        [InlineData("100.128.0.1", "100.128.0.1")]
        [InlineData("2a00:1450:4001:80b::200e", "2a00:1450:4001:80b::200e")]
        [InlineData("::ffff:85.184.162.75", "85.184.162.75")]
        public void A_public_address_is_looked_up_as_itself(string address, string expected)
        {
            Assert.Equal(expected, SenderAddress.PublicOrNull(IPAddress.Parse(address))?.ToString());
        }

        [Fact]
        public void No_address_is_not_looked_up()
        {
            Assert.Null(SenderAddress.PublicOrNull(null));
        }

        // INET_ATON's number - the list's ipFrom and ipTo are written with it (dennis.dk's ip2long). A wrong
        // byte order finds another country silently, so it is pinned.
        [Theory]
        [InlineData("0.0.0.0", 0u)]
        [InlineData("1.0.0.0", 16_777_216u)]
        [InlineData("85.184.162.75", 1_438_163_531u)]
        [InlineData("255.255.255.255", uint.MaxValue)]
        [InlineData("::ffff:85.184.162.75", 1_438_163_531u)]
        public void An_address_is_the_lists_number(string address, uint expected)
        {
            Assert.Equal(expected, CountryTableLookup.NumberOf(IPAddress.Parse(address)));
        }

        [Fact]
        public void The_range_holding_the_address_gives_its_country()
        {
            uint address = CountryTableLookup.NumberOf(IPAddress.Parse("85.184.162.75"));

            Assert.Equal(new CountryAnswer("DK", "Denmark"), CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark, address));
            Assert.Equal(
                new CountryAnswer("DK", "Denmark"),
                CountryTableLookup.CountryOf(new CountryRange(0, uint.MaxValue, " dk ", " Denmark "), address));
        }

        // No range, an address past the range's end (a gap in the list), "ZZ" (the list's "no country":
        // private networks and the like), or a code or name that is not one: no country - never a wrong
        // one. A name longer than its column is cut to 50.
        [Fact]
        public void A_range_that_does_not_place_the_address_gives_no_country()
        {
            uint address = CountryTableLookup.NumberOf(IPAddress.Parse("85.184.162.75"));

            Assert.Null(CountryTableLookup.CountryOf(null, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { To = address - 1 }, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { From = address + 1 }, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { Code = "ZZ", Name = "Unknown" }, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { Code = "DNK" }, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { Code = "D1" }, address));
            Assert.Null(CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { Name = " " }, address));

            Assert.Equal(
                CountryTableLookup.NameLength,
                CountryTableLookup.CountryOf(CountryTableLookupTests.Denmark with { Name = new string('S', 80) }, address)!.Name.Length);
        }

        [Fact]
        public async Task A_public_address_is_asked_of_the_list_by_its_number()
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);
            CountryTableLookup lookup = CountryTableLookupTests.Lookup(table);

            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupAsync(IPAddress.Parse("85.184.162.75")));
            Assert.Equal([1_438_163_531u], table.Asked);
        }

        // The list is IPv4 only, as the site is (no AAAA record): an IPv6 sender gets no country and the
        // list is not asked; a private one neither.
        [Theory]
        [InlineData("2a00:1450:4001:80b::200e")]
        [InlineData("192.168.30.11")]
        public async Task An_IPv6_or_private_address_is_not_asked_of_the_list(string address)
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);

            Assert.Null(await CountryTableLookupTests.Lookup(table).LookupAsync(IPAddress.Parse(address)));
            Assert.Empty(table.Asked);
        }

        // ###########################################################################################
        // The server's own country - for views from its own network - is the setting's code with the
        // list's name for it, found once. Not set, not a code, "ZZ", or a code the list does not have:
        // no country.
        // ###########################################################################################
        [Fact]
        public async Task The_servers_own_country_is_the_settings_code_with_the_lists_name_found_once()
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);
            CountryTableLookup lookup = CountryTableLookupTests.Lookup(table, ownCode: " dk");

            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupOwnAsync());
            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupOwnAsync());
            Assert.Equal(["DK"], table.NamesAsked);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("Denmark")]
        [InlineData("ZZ")]
        [InlineData("SE")]
        public async Task Without_a_country_the_list_has_the_server_has_none(string? ownCode)
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);

            Assert.Null(await CountryTableLookupTests.Lookup(table, ownCode).LookupOwnAsync());
        }

        // The setting is read as the service starts (code review, 2026-12-12): one not set, or a code the list does not have,
        // stays so until a restart. It is said ONCE in the journal - the views from the server's own network lost their
        // country with nothing saying why - and the list, with no index on the code, is not scanned again at every batch.
        [Theory]
        [InlineData(null, 0)]
        [InlineData("Denmark", 0)]
        [InlineData("SE", 1)]
        public async Task A_server_country_beyond_finding_is_said_once_and_not_asked_again(string? ownCode, int timesAsked)
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);
            var log = new RecordingLogger();
            var lookup = new CountryTableLookup(table, ownCode, log, TimeProvider.System);

            Assert.Null(await lookup.LookupOwnAsync());
            Assert.Null(await lookup.LookupOwnAsync());
            Assert.Null(await lookup.LookupOwnAsync());

            Assert.Equal(timesAsked, table.NamesAsked.Count);
            string said = Assert.Single(log.Warnings);
            Assert.Contains("ServerCountryCode", said);
        }

        // A list that could not be read says nothing of the code: asked again once the pause has passed, and found then -
        // never remembered as a code the list does not have.
        [Fact]
        public async Task A_server_country_the_list_could_not_be_asked_about_is_asked_again()
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark) { Failure = new InvalidOperationException("SELECT command denied") };
            var time = new MovingTime(new DateTimeOffset(2026, 12, 12, 12, 0, 0, TimeSpan.Zero));
            var log = new RecordingLogger();
            var lookup = new CountryTableLookup(table, "DK", log, time);

            Assert.Null(await lookup.LookupOwnAsync());

            table.Failure = null;
            time.Now = time.Now.Add(CountryTableLookup.FailureBackoff);

            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupOwnAsync());
            Assert.DoesNotContain(log.Warnings, words => words.Contains("ServerCountryCode", StringComparison.Ordinal));
        }

        // ###########################################################################################
        // *** A FAILED LOOKUP PAUSES LOOKING UP, FOR EVERY ADDRESS (code review, 2026-09-29, kept). ***
        // A list that cannot be read (no grant, the database down) is asked once, and then not until
        // FailureBackoff has passed - the view or check-in stored without a country meanwhile.
        // ###########################################################################################
        [Fact]
        public async Task After_a_failure_no_address_is_looked_up_until_the_pause_has_passed()
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark) { Failure = new InvalidOperationException("SELECT command denied") };
            var time = new MovingTime(new DateTimeOffset(2026, 12, 12, 12, 0, 0, TimeSpan.Zero));
            CountryTableLookup lookup = CountryTableLookupTests.Lookup(table, time: time);

            Assert.Null(await lookup.LookupAsync(IPAddress.Parse("85.184.162.75")));
            Assert.Single(table.Asked);

            // Another address, a minute later: not asked.
            time.Now = time.Now.AddMinutes(1);
            table.Failure = null;
            Assert.Null(await lookup.LookupAsync(IPAddress.Parse("85.184.1.1")));
            Assert.Single(table.Asked);

            // Once the pause has passed, it asks again.
            time.Now = time.Now.Add(CountryTableLookup.FailureBackoff);
            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupAsync(IPAddress.Parse("85.184.1.1")));
            Assert.Equal(2, table.Asked.Count);
        }

        // A lookup cancelled because the SENDER went away says nothing about the list, and must not stop
        // everybody else's countries being found.
        [Fact]
        public async Task A_lookup_the_sender_cancelled_pauses_nothing()
        {
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark);
            CountryTableLookup lookup = CountryTableLookupTests.Lookup(table);

            using var gone = new CancellationTokenSource();
            await gone.CancelAsync();

            Assert.Null(await lookup.LookupAsync(IPAddress.Parse("85.184.162.75"), gone.Token));
            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupAsync(IPAddress.Parse("85.184.162.75")));
        }

        // The database may answer a cancelled query with an error of its own rather than OperationCanceledException (code
        // review, 2026-12-12): with the sender gone that too says nothing about the list, and pauses nothing.
        [Fact]
        public async Task A_lookup_the_sender_cancelled_pauses_nothing_whatever_the_database_answered()
        {
            using var gone = new CancellationTokenSource();
            var table = new FakeCountryTable(CountryTableLookupTests.Denmark) { Failure = new InvalidOperationException("Query execution was interrupted") };
            table.BeforeAnswer = () => gone.Cancel();
            CountryTableLookup lookup = CountryTableLookupTests.Lookup(table);

            Assert.Null(await lookup.LookupAsync(IPAddress.Parse("85.184.162.75"), gone.Token));

            table.Failure = null;
            table.BeforeAnswer = null;
            Assert.Equal(new CountryAnswer("DK", "Denmark"), await lookup.LookupAsync(IPAddress.Parse("85.184.162.75")));
        }

        private static CountryTableLookup Lookup(FakeCountryTable table, string? ownCode = null, TimeProvider? time = null) =>
            new(table, ownCode, NullLogger.Instance, time ?? TimeProvider.System);

        // A list of ranges in memory, answering as MySqlCountryTable's queries do, and what it was asked.
        private sealed class FakeCountryTable(params CountryRange[] ranges) : ICountryTable
        {
            public List<uint> Asked { get; } = [];

            public List<string> NamesAsked { get; } = [];

            public Exception? Failure { get; set; }

            // Run as a question comes in, before it is answered - a sender going away in the middle of it.
            public Action? BeforeAnswer { get; set; }

            public Task<CountryRange?> RangeAtAsync(uint address, CancellationToken cancellationToken = default)
            {
                this.Asked.Add(address);
                cancellationToken.ThrowIfCancellationRequested();
                this.BeforeAnswer?.Invoke();

                if (this.Failure is Exception failure)
                    return Task.FromException<CountryRange?>(failure);

                return Task.FromResult(ranges.Where(range => range.From <= address).OrderByDescending(range => range.From).FirstOrDefault());
            }

            public Task<string?> NameOfAsync(string code, CancellationToken cancellationToken = default)
            {
                this.NamesAsked.Add(code);

                if (this.Failure is Exception failure)
                    return Task.FromException<string?>(failure);

                return Task.FromResult(ranges.FirstOrDefault(range => range.Code == code)?.Name);
            }
        }

        private sealed class MovingTime(DateTimeOffset now) : TimeProvider
        {
            public DateTimeOffset Now { get; set; } = now;

            public override DateTimeOffset GetUtcNow() => this.Now;
        }

        // The warnings logged, as written.
        private sealed class RecordingLogger : ILogger
        {
            public List<string> Warnings { get; } = [];

            public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

            public bool IsEnabled(LogLevel logLevel) => true;

            public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
            {
                if (logLevel == LogLevel.Warning)
                    this.Warnings.Add(formatter(state, exception));
            }
        }
    }
}
