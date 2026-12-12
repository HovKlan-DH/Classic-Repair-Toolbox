using System.Net;
using CRT.Server.Handlers.Usage;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Covers CheckInFlow - storing CRT's launch check-in in crt_update, the service's job since
    // 2026-10-03.
    //
    // WHAT MUST HOLD: a row the Fun facts page counts as it counted every earlier one - the
    // version, the operating system and a two-letter country - and, since 2026-12-12 (owner
    // decision: option C), NO ADDRESS, and at most one row per sender a day, so a row with no address
    // stands for one installation in use on its day; nothing stored from the server's own network;
    // and anything not from CRT refused without a lookup.
    // ###########################################################################################
    public sealed class CheckInFlowTests
    {
        private static readonly IPAddress Sender = IPAddress.Parse("85.184.162.75");

        private static readonly CountryAnswer Denmark = new("DK", "Denmark");

        private static readonly DateOnly Today = new(2026, 12, 12);

        private static CheckInRequest Request(
            string? userAgent = "CRT 2026.10.0",
            string? control = CheckInContract.ControlValue,
            string? os = "Windows",
            string? osVersion = "Microsoft Windows 10.0.19045",
            string? cpu = "64-bit",
            string? dayNumber = null) =>
            new(userAgent, control, os, osVersion, cpu, dayNumber);

        private static Task<CheckInOutcome> RecordAsync(
            CheckInRequest request,
            FakeCheckInStore store,
            FakeCountryLookup? countries = null,
            IPAddress? sender = null,
            CheckInsCountedToday? counted = null,
            DateOnly? today = null) =>
            CheckInFlow.RecordAsync(
                request,
                sender ?? CheckInFlowTests.Sender,
                countries ?? new FakeCountryLookup(CheckInFlowTests.Denmark),
                store,
                counted ?? new CheckInsCountedToday(),
                today ?? CheckInFlowTests.Today);

        [Fact]
        public async Task A_check_in_is_one_row_as_check_ins_have_always_been_written()
        {
            var store = new FakeCheckInStore();

            CheckInOutcome outcome = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store);

            Assert.True(outcome.IsStored);
            Assert.False(outcome.IsRefused);

            CheckInRow row = Assert.Single(store.Rows);
            Assert.Equal("CRT 2026.10.0", row.Version);
            Assert.Equal(("Windows", "Microsoft Windows 10.0.19045", "64-bit"), (row.OsHighlevel, row.OsVersion, row.Cpu));
            Assert.Equal(("DK", "Denmark"), (row.CountryCode, row.CountryName));
            Assert.Equal("""{"status":"success","countryCode":"DK","country":"Denmark"}""", row.ApiJson);
        }

        // ###########################################################################################
        // *** NO ADDRESS IS STORED (owner decision, 2026-12-12: "remove the IP address from the 'ping
        // home' feature"). *** A row has nowhere to put one - the store writes ipaddr empty - and
        // nothing the row holds is the sender's address in another field.
        // ###########################################################################################
        [Fact]
        public async Task A_check_in_row_holds_no_address()
        {
            Assert.DoesNotContain(
                typeof(CheckInRow).GetProperties(),
                property => property.Name.Contains("Ip", StringComparison.OrdinalIgnoreCase) ||
                            property.Name.Contains("Address", StringComparison.OrdinalIgnoreCase));

            var store = new FakeCheckInStore();
            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store);

            CheckInRow row = Assert.Single(store.Rows);
            Assert.DoesNotContain(
                new[] { row.Version, row.OsHighlevel, row.OsVersion, row.Cpu, row.CountryCode, row.CountryName, row.ApiJson },
                text => text.Contains("85.184.162.75", StringComparison.Ordinal));
        }

        // An IPv4 sender seen through an IPv6 socket is looked up as the plain IPv4 address - the list of
        // countries is IPv4 only - and counted as the same sender either way.
        [Fact]
        public async Task An_ipv4_address_carried_in_ipv6_is_looked_up_and_counted_as_ipv4()
        {
            var store = new FakeCheckInStore();
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);
            var counted = new CheckInsCountedToday();

            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, countries, IPAddress.Parse("::ffff:85.184.162.75"), counted);
            CheckInOutcome again = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, countries, CheckInFlowTests.Sender, counted);

            Assert.Equal([CheckInFlowTests.Sender], countries.Asked);
            Assert.True(again.IsAlreadyCountedToday);
            Assert.Single(store.Rows);
        }

        // ###########################################################################################
        // *** A SENDER COUNTS ONCE A DAY. *** Every CRT before 4.1 checks in at every launch, and with no
        // address in the rows each launch would count as an installation: the second check-in of a
        // sender - its address and all it says of itself - on the same day is answered, so CRT is
        // content, and neither looked up nor stored. The next day it counts again.
        // ###########################################################################################
        [Fact]
        public async Task A_senders_second_check_in_of_the_day_is_answered_and_not_stored()
        {
            var store = new FakeCheckInStore();
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);
            var counted = new CheckInsCountedToday();

            CheckInOutcome first = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, countries, counted: counted);
            CheckInOutcome second = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, countries, counted: counted);

            Assert.True(first.IsStored);
            Assert.False(second.IsRefused);
            Assert.False(second.IsStored);
            Assert.False(second.IsFromLocalNetwork);
            Assert.True(second.IsAlreadyCountedToday);
            Assert.Single(store.Rows);
            Assert.Single(countries.Asked);

            CheckInOutcome nextDay = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(), store, countries, counted: counted, today: CheckInFlowTests.Today.AddDays(1));

            Assert.True(nextDay.IsStored);
            Assert.Equal(2, store.Rows.Count);
        }

        // Another installation the same day is another sender: another address, or the same address saying
        // something else of itself - another version, operating system or CPU (two machines at home).
        [Theory]
        [InlineData("85.184.162.76", "CRT 2026.10.0", "Windows", "64-bit")]
        [InlineData("85.184.162.75", "CRT 4.1.0", "Windows", "64-bit")]
        [InlineData("85.184.162.75", "CRT 2026.10.0", "Linux", "64-bit")]
        [InlineData("85.184.162.75", "CRT 2026.10.0", "Windows", "ARM64")]
        public async Task Another_sender_the_same_day_is_counted(string address, string version, string os, string cpu)
        {
            var store = new FakeCheckInStore();
            var counted = new CheckInsCountedToday();

            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, counted: counted);
            CheckInOutcome other = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(userAgent: version, os: os, cpu: cpu), store, sender: IPAddress.Parse(address), counted: counted);

            Assert.True(other.IsStored);
            Assert.Equal(2, store.Rows.Count);
        }

        // What a check-in says of itself is the sender's to choose (code review, 2026-12-12, Security): one address making up a
        // new operating system version for every check-in stored a row for each - an installation on every chart, up to the
        // rate limit's 60 an hour. Past a household's few machines it is answered, and neither looked up nor stored.
        [Fact]
        public async Task One_address_making_up_setups_stores_no_more_than_a_households_few()
        {
            var store = new FakeCheckInStore();
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);
            var counted = new CheckInsCountedToday();

            for (int made = 1; made <= CheckInsCountedToday.MostSendersPerConnection + 5; made++)
            {
                CheckInOutcome outcome = await CheckInFlowTests.RecordAsync(
                    CheckInFlowTests.Request(osVersion: $"Microsoft Windows 10.0.{made}"), store, countries, counted: counted);

                Assert.False(outcome.IsRefused);
                Assert.Equal(made <= CheckInsCountedToday.MostSendersPerConnection, outcome.IsStored);
            }

            Assert.Equal(CheckInsCountedToday.MostSendersPerConnection, store.Rows.Count);
            Assert.Equal(CheckInsCountedToday.MostSendersPerConnection, countries.Asked.Count);
        }

        // A home holds a whole IPv6 /64 and is given a /56 (code reviews, 2026-12-12, Security): counted by address, a sender took a
        // new one for every check-in and the limit above never held. A connection is a household's - an IPv6 address's /56 - so
        // new addresses in one /56 are one connection, and the same installation under a phone's changing addresses one sender.
        [Fact]
        public async Task New_IPv6_addresses_in_one_households_network_are_one_connection()
        {
            var store = new FakeCheckInStore();
            var counted = new CheckInsCountedToday();

            CheckInOutcome first = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(), store, sender: IPAddress.Parse("2a00:1450:4001:80b::1"), counted: counted);
            CheckInOutcome sameInstallation = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(), store, sender: IPAddress.Parse("2a00:1450:4001:80b:9d3e::77"), counted: counted);

            Assert.True(first.IsStored);
            Assert.True(sameInstallation.IsAlreadyCountedToday);

            for (int made = 1; made <= CheckInsCountedToday.MostSendersPerConnection + 5; made++)
            {
                await CheckInFlowTests.RecordAsync(
                    CheckInFlowTests.Request(osVersion: $"Microsoft Windows 10.0.{made}"),
                    store,
                    sender: IPAddress.Parse($"2a00:1450:4001:8{made:x2}::1"),
                    counted: counted);
            }

            Assert.Equal(CheckInsCountedToday.MostSendersPerConnection, store.Rows.Count);

            // Another /56 is another connection.
            CheckInOutcome otherNetwork = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(), store, sender: IPAddress.Parse("2a00:1450:4001:90b::1"), counted: counted);
            Assert.True(otherNetwork.IsStored);
        }

        // ###########################################################################################
        // *** CRT 4.1's DAY NUMBER (owner request, 2026-12-12). *** Two identical computers behind one connection - the same
        // version, operating system and CPU - were one sender and one row; each sending a day number of its own they are two
        // rows, and the same number again that day is answered and not stored.
        // ###########################################################################################
        [Fact]
        public async Task Two_identical_computers_behind_one_connection_are_two_rows_by_their_day_numbers()
        {
            var store = new FakeCheckInStore();
            var counted = new CheckInsCountedToday();
            string first = CheckInContract.NewDayNumber();

            CheckInOutcome one = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(userAgent: "CRT 4.1.0", dayNumber: first), store, counted: counted);
            CheckInOutcome other = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(userAgent: "CRT 4.1.0", dayNumber: CheckInContract.NewDayNumber()), store, counted: counted);
            CheckInOutcome sentAgain = await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(userAgent: "CRT 4.1.0", dayNumber: first), store, counted: counted);

            Assert.True(one.IsStored);
            Assert.True(other.IsStored);
            Assert.True(sentAgain.IsAlreadyCountedToday);
            Assert.Equal(2, store.Rows.Count);
        }

        // A day number not shaped as CRT makes one is no day number (CheckInContract.IsDayNumber): the check-in is counted as an
        // older CRT's, by connection and setup - so writing anything there counts a sender no more often than leaving it out.
        [Theory]
        [InlineData("not a day number")]
        [InlineData("0123456789ABCDEF0123456789ABCDEF")]
        [InlineData("0123456789abcdef")]
        public async Task A_day_number_not_shaped_as_CRT_makes_one_counts_as_none(string madeUp)
        {
            var store = new FakeCheckInStore();
            var counted = new CheckInsCountedToday();

            CheckInOutcome first = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(dayNumber: madeUp), store, counted: counted);
            CheckInOutcome again = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(dayNumber: madeUp + "x"), store, counted: counted);
            CheckInOutcome without = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, counted: counted);

            Assert.True(first.IsStored);
            Assert.True(again.IsAlreadyCountedToday);
            Assert.True(without.IsAlreadyCountedToday);
            Assert.Single(store.Rows);
        }

        // The number counts the sender and nothing more: the row has no field for it, and none of its fields holds it.
        [Fact]
        public async Task The_day_number_is_never_stored()
        {
            Assert.DoesNotContain(
                typeof(CheckInRow).GetProperties(),
                property => property.Name.Contains("Day", StringComparison.OrdinalIgnoreCase) ||
                            property.Name.Contains("Number", StringComparison.OrdinalIgnoreCase));

            var store = new FakeCheckInStore();
            string number = CheckInContract.NewDayNumber();
            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(dayNumber: number), store);

            CheckInRow row = Assert.Single(store.Rows);
            Assert.DoesNotContain(
                new[] { row.Version, row.OsHighlevel, row.OsVersion, row.Cpu, row.CountryCode, row.CountryName, row.ApiJson },
                text => text.Contains(number, StringComparison.Ordinal));
        }

        // A check-in the database refused was never stored, so it was never counted either: the sender's
        // next check-in that day is stored - with CRT 4.1's day number as without one.
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task A_check_in_the_database_refused_does_not_count_as_the_days(bool withDayNumber)
        {
            var store = new FakeCheckInStore { RecordFailure = new InvalidOperationException("The database is down") };
            var counted = new CheckInsCountedToday();
            CheckInRequest request = CheckInFlowTests.Request(dayNumber: withDayNumber ? CheckInContract.NewDayNumber() : null);

            await Assert.ThrowsAsync<InvalidOperationException>(
                () => CheckInFlowTests.RecordAsync(request, store, counted: counted));

            CheckInOutcome again = await CheckInFlowTests.RecordAsync(request, store, counted: counted);

            Assert.True(again.IsStored);
            Assert.Single(store.Rows);
        }

        [Fact]
        public async Task The_country_is_looked_up_for_the_senders_address()
        {
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);

            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), new FakeCheckInStore(), countries);

            Assert.Equal([CheckInFlowTests.Sender], countries.Asked);
            Assert.Equal(0, countries.AskedOwn);
        }

        // A lookup that finds nothing costs the country, never the row - stored as such a row has
        // always been: an empty code and name, and "{}".
        [Fact]
        public async Task A_failed_lookup_stores_the_row_without_a_country()
        {
            var store = new FakeCheckInStore();

            await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, new FakeCountryLookup(answer: null));

            CheckInRow row = Assert.Single(store.Rows);
            Assert.Equal((string.Empty, string.Empty, "{}"), (row.CountryCode, row.CountryName, row.ApiJson));
        }

        // ###########################################################################################
        // The project owner's own machines: answered, so CRT is content, and never stored or looked
        // up - the old "192.168." rule, widened to every address that places nobody.
        // ###########################################################################################
        [Theory]
        [InlineData("192.168.30.11")]
        [InlineData("10.0.0.5")]
        [InlineData("127.0.0.1")]
        [InlineData("::ffff:192.168.30.11")]
        public async Task A_check_in_from_a_local_network_is_answered_and_not_stored(string address)
        {
            var store = new FakeCheckInStore();
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);

            CheckInOutcome outcome = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(), store, countries, IPAddress.Parse(address));

            Assert.False(outcome.IsRefused);
            Assert.False(outcome.IsStored);
            Assert.True(outcome.IsFromLocalNetwork);
            Assert.Empty(store.Rows);
            Assert.Empty(countries.Asked);
            Assert.Equal(0, countries.AskedOwn);
        }

        [Fact]
        public async Task No_sender_address_at_all_is_not_stored()
        {
            var store = new FakeCheckInStore();

            CheckInOutcome outcome = await CheckInFlow.RecordAsync(
                CheckInFlowTests.Request(), sender: null, new FakeCountryLookup(CheckInFlowTests.Denmark), store, new CheckInsCountedToday(), CheckInFlowTests.Today);

            Assert.True(outcome.IsFromLocalNetwork);
            Assert.Empty(store.Rows);
        }

        // ###########################################################################################
        // Not a CRT check-in: refused, with nothing stored and nobody looked up. The control field
        // must say exactly "CRT", as it always has had to.
        // ###########################################################################################
        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("crt")]
        [InlineData("CRT ")]
        [InlineData("Commodore Repair Toolbox")]
        public async Task A_check_in_whose_control_is_not_CRT_is_refused(string? control)
        {
            var store = new FakeCheckInStore();
            var countries = new FakeCountryLookup(CheckInFlowTests.Denmark);

            CheckInOutcome outcome = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(control: control), store, countries);

            Assert.True(outcome.IsRefused);
            Assert.Empty(store.Rows);
            Assert.Empty(countries.Asked);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("curl/8.5.0")]
        [InlineData("CRT 2026.10.0+abc123")]
        public async Task A_check_in_without_a_CRT_version_is_refused(string? userAgent)
        {
            var store = new FakeCheckInStore();

            CheckInOutcome outcome = await CheckInFlowTests.RecordAsync(CheckInFlowTests.Request(userAgent: userAgent), store);

            Assert.True(outcome.IsRefused);
            Assert.Empty(store.Rows);
        }

        // The Fun facts page prints these fields: markup goes, a long value is cut to the length
        // board views keep, and a missing one is stored empty, as it always has been.
        [Fact]
        public async Task The_machine_fields_are_stripped_cut_and_never_missing()
        {
            var store = new FakeCheckInStore();

            await CheckInFlowTests.RecordAsync(
                CheckInFlowTests.Request(os: "<b>Linux</b>", osVersion: new string('x', 300), cpu: null),
                store);

            CheckInRow row = Assert.Single(store.Rows);
            Assert.Equal("Linux", row.OsHighlevel);
            Assert.Equal(BoardViewRules.OsVersionLength, row.OsVersion.Length);
            Assert.Equal(string.Empty, row.Cpu);
        }
    }
}
