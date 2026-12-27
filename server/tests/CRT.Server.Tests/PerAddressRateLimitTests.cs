using System.Net;
using CRT.Server.Handlers;
using Microsoft.AspNetCore.Http;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // PerAddressRateLimit - the one limiter the anonymous routes (feedback, the check-in, board
    // views, CRT 2.x's contribution upload) share (code review, 2026-10-04: it was four copies).
    // ###########################################################################################
    public sealed class PerAddressRateLimitTests
    {
        [Fact]
        public void Requests_are_counted_by_the_connections_address()
        {
            var context = new DefaultHttpContext();
            context.Connection.RemoteIpAddress = IPAddress.Parse("192.0.2.7");

            Assert.Equal("192.0.2.7", PerAddressRateLimit.PartitionOf(context));
        }

        // ###########################################################################################
        // *** AN IPv6 CALLER IS ITS /64 NETWORK (code review, 2026-12-07 - Security). *** Feedback, the check-in, board views and
        // CRT 2.x's upload were counted per address, and a home or a phone holds a whole /64 - so a sender took a new address for
        // every ten feedback mails, without end. Counted as the oscilloscope models are (OscilloscopeModelFlows.ConnectionOf).
        // ###########################################################################################
        [Fact]
        public void Requests_from_one_IPv6_network_are_counted_together()
        {
            static string Of(string address)
            {
                var context = new DefaultHttpContext();
                context.Connection.RemoteIpAddress = IPAddress.Parse(address);

                return PerAddressRateLimit.PartitionOf(context);
            }

            Assert.Equal(Of("2001:db8:5:7::1"), Of("2001:db8:5:7:abcd:ef01:2345:6789"));
            Assert.NotEqual(Of("2001:db8:5:7::1"), Of("2001:db8:5:8::1"));
            Assert.Equal("192.0.2.7", Of("::ffff:192.0.2.7"));
        }

        // A request with no address shares one bucket rather than going unlimited.
        [Fact]
        public void A_request_with_no_address_shares_one_bucket()
        {
            Assert.Equal("unknown", PerAddressRateLimit.PartitionOf(new DefaultHttpContext()));
        }

        // *** THE COLLECTIONS' REQUESTS COUNT PER HOUSEHOLD - AN IPv6 /56 (code review, 2026-11-28, Security) *** - as their day's
        // limits do: they need no account since server 17.0.0, and a script took a new address of its /56 for every request.
        [Fact]
        public void The_collections_requests_are_counted_per_household()
        {
            static string Of(string address)
            {
                var context = new DefaultHttpContext();
                context.Connection.RemoteIpAddress = IPAddress.Parse(address);

                return CRT.Server.Handlers.Collections.CollectionEndpoints.PartitionOf(context);
            }

            Assert.Equal(Of("2001:db8:5:7::1"), Of("2001:db8:5:ff:abcd::2"));
            Assert.NotEqual(Of("2001:db8:5:7::1"), Of("2001:db8:6:7::1"));
            Assert.Equal("192.0.2.7", Of("192.0.2.7"));
            Assert.Equal("unknown", CRT.Server.Handlers.Collections.CollectionEndpoints.PartitionOf(new DefaultHttpContext()));
        }

        // ###########################################################################################
        // *** ONE COPY. *** A fixed-window limiter is built in PerAddressRateLimit and nowhere else in
        // the service, so a change to how an address is taken cannot reach three routes and miss the
        // fourth.
        // ###########################################################################################
        [Fact]
        public void No_other_source_file_of_the_service_builds_a_fixed_window_limiter()
        {
            string server = Path.Combine(ServerRouteTable.RepositoryRoot(), "server", "src", "CRT.Server");

            List<string> builders = Directory
                .EnumerateFiles(server, "*.cs", SearchOption.AllDirectories)
                .Where(path => !path.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}", StringComparison.Ordinal) &&
                               !path.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.Ordinal))
                .Where(path => File.ReadAllText(path).Contains("GetFixedWindowLimiter(", StringComparison.Ordinal))
                .Select(path => Path.GetFileName(path))
                .ToList();

            Assert.Equal(["PerAddressRateLimit.cs"], builders);
        }
    }
}
