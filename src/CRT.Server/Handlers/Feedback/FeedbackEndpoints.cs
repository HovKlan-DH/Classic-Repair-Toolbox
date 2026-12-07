using System.Text;
using CRT.Server.Configuration;
using CRT.Server.Handlers.Email;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Feedback
{
    // ###########################################################################################
    // FEEDBACK, over HTTP (owner request, 2026-10-03). A rim over FeedbackFormReader and
    // FeedbackFlow and nothing else.
    //
    //   POST /api/feedback   CRT's Feedback tab form -> 200 "Success",
    //                                                   400 nothing to send / an unreadable form,
    //                                                   408 the body arrived too slowly,
    //                                                   413 too large, 415 not a form,
    //                                                   429 too many from this address,
    //                                                   502 the mail could not be sent,
    //                                                   507 no room on the disk for it, or other
    //                                                       uploads arriving at this moment.
    //
    // *** OLDER CRTs REACH IT TOO. *** They post the same form to the old feedback address,
    // /app-feedback/, and Apache forwards that here (INSTALLING.md) - which is why the answer is
    // the plain-text "Success" CRT has always been given rather than JSON: an installed CRT reads
    // exactly that.
    //
    // ANONYMOUS, as feedback has always been: anybody may send it. Limited per address in memory, like
    // board views - and the body to FeedbackContract.MaximumRequestBytes (256 MB), on the route.
    // ###########################################################################################
    public static class FeedbackEndpoints
    {
        public const string RateLimitPolicy = "feedback";

        // Uploads arriving at once (code review, 2026-12-07 - Security): 4 from everybody, 2 from one internet connection (an IPv4
        // address, an IPv6 /64 - a carrier's shared address holds more than one person) - see ReceiveAsync.
        private static readonly ReservedDiskGate UploadGate = new(total: 4, perConnection: 2);

        public const string NoRoom = "The server has no room for this just now.";

        public const string Busy = "The server is receiving other feedback just now - try again in a minute.";

        public static void MapFeedbackEndpoints(this WebApplication app)
        {
            ArgumentNullException.ThrowIfNull(app);

            app.MapPost("/api/" + FeedbackContract.PathUnderApi, FeedbackEndpoints.ReceiveAsync)
                .WithBodyLimit(RequestBodyLimits.FeedbackBytes)
                .RequireRateLimiting(FeedbackEndpoints.RateLimitPolicy);
        }

        // The limiter the route above names - registered with the other services.
        public static void AddFeedbackRateLimit(this IServiceCollection services) =>
            services.AddPerAddressRateLimit(FeedbackEndpoints.RateLimitPolicy, FeedbackFlow.MaxPerAddressPerHour);

        private static async Task<IResult> ReceiveAsync(
            HttpContext context,
            ServerOptions options,
            IEmailSender mailer,
            FeedbackStorage storage,
            ILoggerFactory loggers,
            CancellationToken cancellationToken)
        {
            string root = options.FeedbackRoot!;

            // ###########################################################################################
            // The zip is written to disk before it is unpacked - so ask for room first, and *** HOLD IT WHILE THE UPLOAD ARRIVES
            // (code review, 2026-12-07 - Security). *** Each asked alone, as if no other upload were arriving, and one sent in
            // chunks - naming no length - was not asked at all: enough at once, each writing up to 256 MB, filled the disk. Now
            // at most so many arrive at once (UploadGate), and each holds what it may write - what it declares, else all the
            // route takes (FeedbackFlow.BytesToReserve) - against the reserve with the others', until the request ends.
            // ###########################################################################################
            ReservedDiskGate.Entry place = FeedbackEndpoints.UploadGate.TryEnter(
                Submissions.OscilloscopeModelFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString()) ?? "unknown",
                FeedbackFlow.BytesToReserve(context.Request.ContentLength),
                Program.FreeBytesAt(root),
                options.MinimumFreeDiskBytes);

            // A 507 either way: every CRT ever released words it "no room for the attachments just now - please try again later"
            // (FeedbackWording.Failed), and a 503 would reach them as a bare "HTTP 503".
            if (!place.IsEntered)
            {
                return Results.Text(
                    place.Refusal == GateRefusal.NoRoom ? FeedbackEndpoints.NoRoom : FeedbackEndpoints.Busy,
                    "text/plain",
                    Encoding.UTF8,
                    StatusCodes.Status507InsufficientStorage);
            }

            context.Response.RegisterForDispose(place);

            // *** THE PLACE IS HELD ONLY WHILE THE BODY KEEPS COMING (code review, 2026-12-07 - Security). *** A body slower than
            // FeedbackFormReader.MinimumBytesPerSecond is ended by Kestrel, and the read gives up at BodyDeadline - two connections
            // trickling two uploads each held every place for days. HTTP/1.x alone: Kestrel's HTTP/2 and HTTP/3 streams take no
            // rate but none, and throw (Apache speaks HTTP/1.1 to the service; the deadline holds either way) - as the
            // collections' captures (CollectionEndpoints.BodyOf).
            if ((HttpProtocol.IsHttp11(context.Request.Protocol) || HttpProtocol.IsHttp10(context.Request.Protocol)) &&
                context.Features.Get<Microsoft.AspNetCore.Server.Kestrel.Core.Features.IHttpMinRequestBodyDataRateFeature>() is { } rate)
            {
                rate.MinDataRate = new Microsoft.AspNetCore.Server.Kestrel.Core.MinDataRate(FeedbackFormReader.MinimumBytesPerSecond, TimeSpan.FromSeconds(10));
            }

            // The zip lands beside the feedback folders while it is read, named so it is never
            // taken for one, and is gone again whatever happens.
            string incoming = Path.Combine(root, $".incoming-{Guid.NewGuid():N}.zip");

            try
            {
                FeedbackFormRead read = await FeedbackFormReader.ReadAsync(
                    context.Request.ContentType, context.Request.Body, incoming, FeedbackFormReader.BodyDeadline, cancellationToken);

                if (read.IsRefused)
                    return Results.Text(read.RefusalReason, "text/plain", Encoding.UTF8, read.RefusalStatus);

                // The folder's total and the one-unpack-at-a-time gate are the service's one
                // FeedbackStorage, shared by every feedback.
                var destination = new FeedbackDestination(
                    root,
                    options.FeedbackToAddress!,
                    () => Program.FreeBytesAt(root),
                    options.MinimumFreeDiskBytes,
                    FeedbackFlow.NewReference,
                    options.FeedbackMaxStoredBytes,
                    storage.StoredBytes,
                    UnpackGate: storage.UnpackGate,
                    Saved: storage.Saved,
                    Removed: storage.Removed,
                    ReserveForUnpack: (bytes, free) => place.TryReserveInstead(bytes, free, options.MinimumFreeDiskBytes));

                FeedbackOutcome outcome = await FeedbackFlow.HandleAsync(read.Form!, destination, mailer, cancellationToken);

                // Said without the address or a word of the text - the mail has those.
                ILogger logger = loggers.CreateLogger("CRT.Server.Feedback");

                if (outcome.IsDelivered)
                    logger.LogInformation("Feedback received and mailed: {Reference}, {Files} file(s) saved.", outcome.Reference ?? "no files", outcome.FilesSaved);
                else
                    logger.LogWarning("Feedback NOT delivered ({Status}): {Reference}, {Files} file(s) saved.", outcome.StatusCode, outcome.Reference ?? "no files", outcome.FilesSaved);

                return Results.Text(outcome.Answer, "text/plain", Encoding.UTF8, outcome.StatusCode);
            }
            finally
            {
                try
                {
                    File.Delete(incoming);
                }
                catch (IOException)
                {
                    // Left behind, it is one stray file named so nobody mistakes it.
                }
            }
        }
    }
}
