using System.Threading.RateLimiting;
using Microsoft.AspNetCore.RateLimiting;

namespace CRT.Server.Handlers
{
    // ###########################################################################################
    // THE ANONYMOUS ROUTES' LIMIT: so many requests an hour from one address, counted in memory.
    // Feedback, the launch check-in, board views and CRT 2.x's contribution upload each name a policy
    // of this shape on their route.
    //
    // ONE COPY (code review, 2026-10-04). Each of the four registered its own identical limiter, so
    // a change to how a request's address is taken - a forwarded-address rule, say - had to be made
    // four times, and one missed would quietly limit that route by something else.
    // ###########################################################################################
    public static class PerAddressRateLimit
    {
        public static readonly TimeSpan Window = TimeSpan.FromHours(1);

        // `partitionOf`: whose requests count together, when not one address's (PartitionOf) - the collections count a household,
        // an IPv6 /56, as their day's limits do (code review, 2026-11-28, Security: since server 17.0.0 they need no account, and
        // a script on one /56 took a new address for every request, each with an hour's permits of its own).
        public static void AddPerAddressRateLimit(this IServiceCollection services, string policy, int permitsPerHour, Func<HttpContext, string>? partitionOf = null)
        {
            ArgumentNullException.ThrowIfNull(services);
            ArgumentException.ThrowIfNullOrWhiteSpace(policy);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(permitsPerHour);

            Func<HttpContext, string> partition = partitionOf ?? PerAddressRateLimit.PartitionOf;

            services.AddRateLimiter(limiter =>
            {
                limiter.RejectionStatusCode = StatusCodes.Status429TooManyRequests;

                limiter.AddPolicy(policy, context =>
                    RateLimitPartition.GetFixedWindowLimiter(
                        partition(context),
                        _ => new FixedWindowRateLimiterOptions
                        {
                            PermitLimit = permitsPerHour,
                            Window = PerAddressRateLimit.Window,
                            QueueLimit = 0
                        }));
            });
        }

        // Whose requests count together: the connection's address - an IPv6 one's whole /64 network (code review, 2026-12-07,
        // Security: a home or a phone holds a /64, and counted per address a sender took a new one for every ten feedback mails,
        // without end; Submissions.OscilloscopeModelFlows.ConnectionOf, the oscilloscope models' rule) - or one shared bucket
        // without one.
        public static string PartitionOf(HttpContext context)
        {
            ArgumentNullException.ThrowIfNull(context);

            return Submissions.OscilloscopeModelFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString()) ?? "unknown";
        }
    }
}
