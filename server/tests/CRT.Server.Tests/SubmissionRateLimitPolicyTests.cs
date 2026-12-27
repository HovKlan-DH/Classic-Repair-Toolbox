using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Submissions;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Covers SubmissionRateLimitPolicy - how much one address may submit in a day (security
    // review, 2026-09-25). Contributing needs no account, so before this nothing at all limited
    // how often anybody could create a submission.
    // ###########################################################################################
    public sealed class SubmissionRateLimitPolicyTests
    {
        private static readonly DateTimeOffset Now = new(2026, 9, 25, 12, 0, 0, TimeSpan.Zero);

        private static List<RecentSubmission> Recent(int count, long bytesEach = 0, TimeSpan? ago = null) =>
            Enumerable.Range(0, count)
                .Select(_ => new RecentSubmission(SubmissionRateLimitPolicyTests.Now - (ago ?? TimeSpan.FromHours(1)), bytesEach))
                .ToList();

        [Fact]
        public void An_address_with_room_left_is_allowed()
        {
            Assert.True(SubmissionRateLimitPolicy.Check(
                SubmissionRateLimitPolicyTests.Recent(SubmissionRateLimitPolicy.MaxSubmissionsPerAddress - 1),
                0,
                SubmissionRateLimitPolicyTests.Now).IsAllowed);
        }

        [Fact]
        public void The_count_limit_refuses_and_says_when_to_come_back()
        {
            RateLimitVerdict verdict = SubmissionRateLimitPolicy.Check(
                SubmissionRateLimitPolicyTests.Recent(SubmissionRateLimitPolicy.MaxSubmissionsPerAddress, ago: TimeSpan.FromHours(4)),
                0,
                SubmissionRateLimitPolicyTests.Now);

            Assert.False(verdict.IsAllowed);

            // The oldest entry leaves the window twenty hours from now - that frees the room.
            Assert.Equal(TimeSpan.FromHours(20), verdict.RetryAfter);
        }

        [Fact]
        public void The_byte_budget_refuses_an_upload_that_would_take_it_over()
        {
            long almostAll = SubmissionRateLimitPolicy.MaxUploadBytesPerAddress - 100;

            List<RecentSubmission> recent = SubmissionRateLimitPolicyTests.Recent(1, almostAll);

            Assert.True(SubmissionRateLimitPolicy.Check(recent, 100, SubmissionRateLimitPolicyTests.Now).IsAllowed);
            Assert.False(SubmissionRateLimitPolicy.Check(recent, 101, SubmissionRateLimitPolicyTests.Now).IsAllowed);
        }

        // "Would this one take it over", not "is the bucket already full" - otherwise a single
        // upload larger than the whole budget would slip in because the bucket started empty.
        [Fact]
        public void A_single_upload_larger_than_the_whole_budget_is_refused()
        {
            Assert.False(SubmissionRateLimitPolicy.Check(
                [],
                SubmissionRateLimitPolicy.MaxUploadBytesPerAddress + 1,
                SubmissionRateLimitPolicyTests.Now).IsAllowed);
        }

        // Entries older than the window are ignored rather than trusting the caller to prune them.
        [Fact]
        public void Submissions_older_than_the_window_do_not_count()
        {
            Assert.True(SubmissionRateLimitPolicy.Check(
                SubmissionRateLimitPolicyTests.Recent(
                    SubmissionRateLimitPolicy.MaxSubmissionsPerAddress * 3,
                    SubmissionRateLimitPolicy.MaxUploadBytesPerAddress,
                    ago: SubmissionRateLimitPolicy.Window + TimeSpan.FromMinutes(1)),
                0,
                SubmissionRateLimitPolicyTests.Now).IsAllowed);
        }

        // A negative byte count (a corrupted row, a hostile value) must not buy extra budget.
        [Fact]
        public void A_negative_byte_count_does_not_buy_budget()
        {
            List<RecentSubmission> recent =
            [
                new(SubmissionRateLimitPolicyTests.Now - TimeSpan.FromHours(1), -SubmissionRateLimitPolicy.MaxUploadBytesPerAddress),
                new(SubmissionRateLimitPolicyTests.Now - TimeSpan.FromHours(1), SubmissionRateLimitPolicy.MaxUploadBytesPerAddress)
            ];

            Assert.False(SubmissionRateLimitPolicy.Check(recent, 1, SubmissionRateLimitPolicyTests.Now).IsAllowed);
        }

        // ###########################################################################################
        // *** AN IPv6 SENDER IS ITS /64, AND THE DATABASE FINDS IT BY TEXT FIRST (code review, 2026-12-07 - Security). ***
        // created_ip keeps the address as .NET writes it, so the query narrows by the text every address of the network
        // begins with - which its index can use - and then compares the network itself. That text must begin EVERY
        // address of the network, however .NET shortens its zeros, or a sender's own rows go uncounted: tried here over
        // networks and hosts with zero groups anywhere.
        // ###########################################################################################
        [Fact]
        public void Every_address_of_an_IPv6_network_begins_with_its_text_and_has_its_network()
        {
            var random = new Random(20261207);

            for (int round = 0; round < 5000; round++)
            {
                byte[] network = SubmissionRateLimitPolicyTests.Groups(random, 4);
                byte[] address = [.. network, .. SubmissionRateLimitPolicyTests.Groups(random, 4)];
                byte[] elsewhere = [.. SubmissionRateLimitPolicyTests.Groups(random, 4), .. address[8..]];

                // An address of all-zero first groups is the IPv4 inside IPv6 .NET writes in dots - no IPv6 sender.
                if (network.All(value => value == 0))
                    continue;

                string text = new System.Net.IPAddress(address).ToString();
                SenderNetwork? sender = SubmissionRateLimitPolicy.NetworkOf(text);

                Assert.NotNull(sender);
                Assert.Equal(network, sender!.Prefix);
                Assert.StartsWith(sender.TextPrefix, text, StringComparison.Ordinal);
                Assert.True(SubmissionRateLimitPolicy.IsSameSender(new System.Net.IPAddress([.. network, 0, 0, 0, 0, 0, 0, 0, 1]).ToString(), text));

                if (!elsewhere.AsSpan(0, 8).SequenceEqual(network))
                    Assert.False(SubmissionRateLimitPolicy.IsSameSender(new System.Net.IPAddress(elsewhere).ToString(), text));
            }
        }

        [Fact]
        public void An_IPv4_address_is_its_own_sender_and_the_text_stops_before_a_zero_group()
        {
            Assert.Null(SubmissionRateLimitPolicy.NetworkOf("192.0.2.1"));
            Assert.Null(SubmissionRateLimitPolicy.NetworkOf("::ffff:192.0.2.1"));
            Assert.Null(SubmissionRateLimitPolicy.NetworkOf("no address"));
            Assert.True(SubmissionRateLimitPolicy.IsSameSender("192.0.2.1", "192.0.2.1"));
            Assert.False(SubmissionRateLimitPolicy.IsSameSender("192.0.2.2", "192.0.2.1"));
            Assert.False(SubmissionRateLimitPolicy.IsSameSender(null, "192.0.2.1"));

            // Groups with no zero among the first four: the text is exactly the network's.
            Assert.Equal("2a02:1234:5678:9abc:", SubmissionRateLimitPolicy.NetworkOf("2a02:1234:5678:9abc::1")!.TextPrefix);

            // A zero group among them: the text stops before it, and the network decides the rest.
            Assert.Equal("2001:db8:", SubmissionRateLimitPolicy.NetworkOf("2001:db8::1:2:3:4")!.TextPrefix);
            Assert.False(SubmissionRateLimitPolicy.IsSameSender("2001:db8:0:1::1", "2001:db8::1"));
        }

        // `count` groups of two bytes, each zero one time in three - zeros are what .NET shortens.
        private static byte[] Groups(Random random, int count)
        {
            byte[] bytes = new byte[count * 2];

            for (int group = 0; group < count; group++)
            {
                if (random.Next(3) == 0)
                    continue;

                bytes[group * 2] = (byte)random.Next(256);
                bytes[(group * 2) + 1] = (byte)random.Next(1, 256);
            }

            return bytes;
        }
    }
}
