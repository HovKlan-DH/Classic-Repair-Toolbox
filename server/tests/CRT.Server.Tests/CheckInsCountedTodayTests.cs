using CRT.Server.Handlers.Usage;
using Handlers.DataHandling;
using Microsoft.Extensions.Logging;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Covers CheckInsCountedToday - a sender counted once a day, in memory only (owner decision,
    // 2026-12-12: option C, no address stored, so the rows of a day count its installations). What
    // must hold: once a day per sender, at most a household's few setups from one connection, a new
    // day starting afresh and never going back, a check-in forgotten when it was never stored - in
    // the day it was counted in - and a full memory counting nobody new rather than forgetting.
    // ###########################################################################################
    public sealed class CheckInsCountedTodayTests
    {
        private static readonly DateOnly Today = new(2026, 12, 12);

        private const string Connection = "85.184.162.75";

        // A check-in with no day number - every CRT before 4.1 - counted by connection and setup.
        private static bool Count(CheckInsCountedToday counted, string connection, string setup, DateOnly today) =>
            counted.TryCount(connection, setup, dayNumber: null, today, out _);

        [Fact]
        public void A_sender_counts_the_first_time_a_day_only()
        {
            var counted = new CheckInsCountedToday();

            Assert.True(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInsCountedTodayTests.Today));
            Assert.False(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInsCountedTodayTests.Today));
            Assert.True(Count(counted, "85.184.162.76", "CRT 4.1.0", CheckInsCountedTodayTests.Today));
        }

        // What a check-in says of itself is the sender's to choose (code review, 2026-12-12, Security): one connection
        // making up a new setup for every check-in stored a row - an installation on every chart - for each, up to the
        // rate limit's 60 an hour. A household's few machines still count, each once; the next setup from that
        // connection does not, while another connection does.
        [Fact]
        public void One_connection_counts_at_most_a_households_few_setups_a_day()
        {
            var counted = new CheckInsCountedToday();

            for (int setup = 0; setup < CheckInsCountedToday.MostSendersPerConnection; setup++)
                Assert.True(Count(counted, CheckInsCountedTodayTests.Connection, $"CRT 4.1.0\nWindows\n10.0.{setup}", CheckInsCountedTodayTests.Today));

            Assert.False(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0\nWindows\n10.0.999", CheckInsCountedTodayTests.Today));
            Assert.True(Count(counted, "85.184.162.76", "CRT 4.1.0\nWindows\n10.0.999", CheckInsCountedTodayTests.Today));

            // The next day the connection has its few again.
            Assert.True(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0\nWindows\n10.0.999", CheckInsCountedTodayTests.Today.AddDays(1)));
        }

        // A new day forgets the day before - so what is remembered is never more than one day's senders.
        [Fact]
        public void A_new_day_starts_afresh_and_forgets_the_day_before()
        {
            var counted = new CheckInsCountedToday();

            Count(counted, "a", "setup", CheckInsCountedTodayTests.Today);
            Count(counted, "b", "setup", CheckInsCountedTodayTests.Today);

            Assert.True(Count(counted, "a", "setup", CheckInsCountedTodayTests.Today.AddDays(1)));
            Assert.Equal(1, counted.Remembered);
        }

        // A check-in whose day was read just before midnight can reach the lock after one of the new day (code review,
        // 2026-12-12). It used to clear the new day's senders and take the day back, so the next check-in of the new day
        // cleared them again and every sender counted in between counted twice. It is counted in the new day - the day
        // its row is stored on, which it is told - and the new day's senders stay.
        [Fact]
        public void A_check_in_of_the_day_before_never_takes_the_day_back()
        {
            var counted = new CheckInsCountedToday();
            DateOnly tomorrow = CheckInsCountedTodayTests.Today.AddDays(1);

            Assert.True(Count(counted, "a", "setup", tomorrow));
            Assert.True(counted.TryCount("b", "setup", dayNumber: null, CheckInsCountedTodayTests.Today, out DateOnly countedOn));
            Assert.Equal(tomorrow, countedOn);
            Assert.Equal(2, counted.Remembered);

            Assert.False(Count(counted, "a", "setup", tomorrow));
            Assert.False(Count(counted, "b", "setup", tomorrow));
        }

        [Fact]
        public void A_check_in_forgotten_counts_again_that_day()
        {
            var counted = new CheckInsCountedToday();

            counted.TryCount("a", "setup", dayNumber: null, CheckInsCountedTodayTests.Today, out DateOnly countedOn);
            counted.Forget("a", "setup", dayNumber: null, countedOn);

            Assert.True(Count(counted, "a", "setup", CheckInsCountedTodayTests.Today));

            // Forgetting for a day that is over changes nothing of today's.
            counted.Forget("a", "setup", dayNumber: null, CheckInsCountedTodayTests.Today.AddDays(-1));
            Assert.False(Count(counted, "a", "setup", CheckInsCountedTodayTests.Today));
        }

        // A check-in read just before midnight, counted in the new day and then refused by the database (code review,
        // 2026-12-12): forgotten in the day it was counted in, so its sender's next check-in that day is stored - forgotten
        // by the day it read, it stayed counted, its retry was answered and not stored, and the installation had no row.
        [Fact]
        public void A_check_in_counted_in_the_new_day_is_forgotten_in_it()
        {
            var counted = new CheckInsCountedToday();
            DateOnly tomorrow = CheckInsCountedTodayTests.Today.AddDays(1);

            Count(counted, "someone else", "setup", tomorrow);
            counted.TryCount("a", "setup", dayNumber: null, CheckInsCountedTodayTests.Today, out DateOnly countedOn);
            counted.Forget("a", "setup", dayNumber: null, countedOn);

            Assert.True(Count(counted, "a", "setup", tomorrow));
        }

        // A setup forgotten gives its connection the place back - else a database failure at each of a household's
        // check-ins would leave the connection unable to count anybody that day.
        [Fact]
        public void A_check_in_forgotten_gives_its_connection_its_place_back()
        {
            var counted = new CheckInsCountedToday();

            for (int setup = 0; setup < CheckInsCountedToday.MostSendersPerConnection; setup++)
                Count(counted, CheckInsCountedTodayTests.Connection, $"setup {setup}", CheckInsCountedTodayTests.Today);

            counted.Forget(CheckInsCountedTodayTests.Connection, "setup 0", dayNumber: null, CheckInsCountedTodayTests.Today);

            // Forgetting one never counted takes nothing more.
            counted.Forget(CheckInsCountedTodayTests.Connection, "never counted", dayNumber: null, CheckInsCountedTodayTests.Today);

            Assert.True(Count(counted, CheckInsCountedTodayTests.Connection, "another setup", CheckInsCountedTodayTests.Today));
            Assert.False(Count(counted, CheckInsCountedTodayTests.Connection, "one more setup", CheckInsCountedTodayTests.Today));
        }

        // Past MostRemembered senders in one day a new sender is not counted, and the memory does not grow (code review,
        // 2026-12-12, Security): emptied instead, as it was, every connection had its few setups again the same day - the
        // very counting the limit per connection shuts. Those already counted stay counted, and the next day starts afresh.
        // As that day's real check-ins are lost from the statistics, it is said in the journal - once, however many follow.
        [Fact]
        public void A_full_memory_counts_nobody_new_rather_than_forget()
        {
            var log = new RecordingLogger();
            var counted = new CheckInsCountedToday(log);

            for (int sender = 0; sender < CheckInsCountedToday.MostRemembered; sender++)
                Count(counted, sender.ToString(System.Globalization.CultureInfo.InvariantCulture), "setup", CheckInsCountedTodayTests.Today);

            Assert.Equal(CheckInsCountedToday.MostRemembered, counted.Remembered);

            Assert.Empty(log.Warnings);

            Assert.False(Count(counted, "one more", "setup", CheckInsCountedTodayTests.Today));
            Assert.False(Count(counted, "yet another", "setup", CheckInsCountedTodayTests.Today));
            Assert.False(Count(counted, "0", "setup", CheckInsCountedTodayTests.Today));
            Assert.Equal(CheckInsCountedToday.MostRemembered, counted.Remembered);
            Assert.Contains("most remembered", Assert.Single(log.Warnings));

            Assert.True(Count(counted, "one more", "setup", CheckInsCountedTodayTests.Today.AddDays(1)));
            Assert.Equal(1, counted.Remembered);
        }

        // ###########################################################################################
        // *** A DAY NUMBER IS THE SENDER (owner request, 2026-12-12: "Will that day-number fix, fix that it can differentiate
        // between two computers behind same IP/connection?" - "OK, do it"). *** Two identical computers behind one connection
        // say the same setup and were one sender; with a day number each, CRT 4.1's, they are two - and a number counted once
        // is not counted again that day. A check-in without one keeps the connection-and-setup rule beside them.
        // ###########################################################################################
        [Fact]
        public void Two_identical_computers_behind_one_connection_count_as_two_by_their_day_numbers()
        {
            var counted = new CheckInsCountedToday();
            string first = CheckInContract.NewDayNumber();
            string second = CheckInContract.NewDayNumber();

            Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", first, CheckInsCountedTodayTests.Today, out _));
            Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", second, CheckInsCountedTodayTests.Today, out _));
            Assert.False(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", first, CheckInsCountedTodayTests.Today, out _));

            // An older CRT of that setup, sending no number, is counted by connection and setup - once.
            Assert.True(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInsCountedTodayTests.Today));
            Assert.False(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInsCountedTodayTests.Today));

            // The next day the same number - which CRT never sends again - would count afresh.
            Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", first, CheckInsCountedTodayTests.Today.AddDays(1), out _));
        }

        // A check-in sent again the same day - its answer lost - carries the same number, and may come from another connection
        // (the laptop moved): it is the same installation, counted once.
        [Fact]
        public void A_day_number_counts_once_whatever_connection_it_comes_from()
        {
            var counted = new CheckInsCountedToday();
            string number = CheckInContract.NewDayNumber();

            Assert.True(counted.TryCount("85.184.162.75", "CRT 4.1.0", number, CheckInsCountedTodayTests.Today, out _));
            Assert.False(counted.TryCount("93.176.82.11", "CRT 4.1.0", number, CheckInsCountedTodayTests.Today, out _));
            Assert.Equal(1, counted.Remembered);
        }

        // A sender making up a new number for every check-in counts no more often than one making up setups (code review,
        // 2026-12-12, Security): a household's few from one connection a day, while another connection still counts.
        [Fact]
        public void Made_up_day_numbers_count_no_more_than_a_households_few()
        {
            var counted = new CheckInsCountedToday();

            for (int made = 1; made <= CheckInsCountedToday.MostSendersPerConnection + 5; made++)
            {
                Assert.Equal(
                    made <= CheckInsCountedToday.MostSendersPerConnection,
                    counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInContract.NewDayNumber(), CheckInsCountedTodayTests.Today, out _));
            }

            // An older CRT behind that connection is one of its few too.
            Assert.False(Count(counted, CheckInsCountedTodayTests.Connection, "CRT 4.0.0", CheckInsCountedTodayTests.Today));
            Assert.True(counted.TryCount("85.184.162.76", "CRT 4.1.0", CheckInContract.NewDayNumber(), CheckInsCountedTodayTests.Today, out _));
        }

        // A check-in with a number the database then refused was never stored: its number counts at the next try, and its place
        // among the connection's few is given back.
        [Fact]
        public void A_day_number_forgotten_counts_again_and_gives_its_place_back()
        {
            var counted = new CheckInsCountedToday();
            string number = CheckInContract.NewDayNumber();

            Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", number, CheckInsCountedTodayTests.Today, out DateOnly countedOn));
            counted.Forget(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", number, countedOn);
            Assert.Equal(0, counted.Remembered);

            for (int other = 1; other < CheckInsCountedToday.MostSendersPerConnection; other++)
                Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", CheckInContract.NewDayNumber(), CheckInsCountedTodayTests.Today, out _));

            Assert.True(counted.TryCount(CheckInsCountedTodayTests.Connection, "CRT 4.1.0", number, CheckInsCountedTodayTests.Today, out _));
        }

        // The warnings logged, as written.
        private sealed class RecordingLogger : ILogger<CheckInsCountedToday>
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
