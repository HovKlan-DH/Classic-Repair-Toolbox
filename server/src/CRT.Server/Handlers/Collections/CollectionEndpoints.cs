using CRT.Server.Configuration;
using CRT.Server.Handlers.Accounts;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // THE COLLECTION ROUTES CRT SHARES THROUGH (2026-11-26) - a RIM over CollectionFlows: each reads the request into plain
    // values, calls one flow, and maps its verdict onto a status code. CollectionContract says how CRT uses them.
    //
    //   PUT    /api/collections/images/{sha256}  a capture's PNG bytes as the body -    200 CollectionImageUploadAnswer
    //                                            or a deep capture's recording (21.1.0)
    //   POST   /api/collections                   CollectionContentRequest               201 CollectionAnswer
    //   PUT    /api/collections/{id}              CollectionContentRequest               200 CollectionAnswer
    //   DELETE /api/collections/{id}                                                     204
    //   PUT    /api/collections/{id}/sharing      CollectionSharingRequest               200 CollectionAnswer (15.1.0)
    //   DELETE /api/collections/{id}/images/{sha256}                                     200 CollectionAnswer (16.1.0)
    //
    // Every refusal is CollectionRefusalAnswer ({ errors: [...] }, and missingImages with 409). Each carries the collection's
    // KEY (CollectionRoutes.OwnerKeyHeader; 400 without - no account since server 17.0.0) and is counted by the internet
    // connection it came from, under a per-address request limit of their own (RateLimitPolicy) - sharing a chip's 40 pins is
    // some 42 requests. Not set up on this server (CollectionsRoot): 503, the same sentence for every route (the group's filter).
    // ###########################################################################################
    public static class CollectionEndpoints
    {
        public const string RateLimitPolicy = "collections";

        // Far above one person sharing - a board's worth of chips in an hour is a few hundred requests.
        public const int PermitsPerAddressPerHour = 2000;

        // Counted per household - an IPv4 address, an IPv6 /56 - as the day's limits are (CollectionFlows.ConnectionOf).
        public static void AddCollectionRateLimit(this IServiceCollection services) =>
            services.AddPerAddressRateLimit(CollectionEndpoints.RateLimitPolicy, CollectionEndpoints.PermitsPerAddressPerHour, CollectionEndpoints.PartitionOf);

        internal static string PartitionOf(HttpContext context) =>
            CollectionEndpoints.ConnectionOf(context) ?? CollectionFlows.UnknownConnection;

        public static void MapCollectionEndpoints(this WebApplication app)
        {
            ArgumentNullException.ThrowIfNull(app);

            RouteGroupBuilder collections = app.MapGroup(CollectionRoutes.Collections).RequireRateLimiting(CollectionEndpoints.RateLimitPolicy);

            // Not set up (CollectionsRoot): EVERY route answers 503 with the same sentence, asked once for the group (code
            // review, 2026-11-27: only the upload, the share and its update asked - the delete answered from the database as if
            // sharing were on).
            collections.AddEndpointFilter(async (invocation, next) =>
                invocation.HttpContext.RequestServices.GetRequiredService<ServerOptions>().IsCollectionSharingConfigured
                    ? await next(invocation)
                    : CollectionEndpoints.Result(CollectionOutcome.Refused(CollectionVerdict.Off, CollectionFlows.NotSetUp)));

            collections.MapPut("/images/{sha256}", CollectionEndpoints.UploadImageAsync).WithBodyLimit(RequestBodyLimits.CollectionImageBytes);
            // Their bodies read by the flow, behind the gate (CollectionFlows.ReceiveContentAsync) - so said here, the type the route
            // takes, for the API's surface and the body limits' guard to see.
            collections.MapPost("", CollectionEndpoints.CreateAsync)
                .Accepts<CollectionContentRequest>(isOptional: true, "application/json")
                .WithBodyLimit(RequestBodyLimits.CollectionContentBytes);
            collections.MapPut("/{id}", CollectionEndpoints.UpdateAsync)
                .Accepts<CollectionContentRequest>(isOptional: true, "application/json")
                .WithBodyLimit(RequestBodyLimits.CollectionContentBytes);
            collections.MapDelete("/{id}", CollectionEndpoints.DeleteAsync);
            collections.MapPut("/{id}/sharing", CollectionEndpoints.SetSharingAsync);
            collections.MapDelete("/{id}/images/{sha256}", CollectionEndpoints.RemoveImageAsync);
        }

        // Bodies read at once - captures and collections' words alike: 16 from everybody (64 MB at most), 2 from one connection
        // (CollectionUploadGate).
        private static readonly CollectionUploadGate UploadGate = new(total: 16, perConnection: 2, wait: TimeSpan.FromSeconds(30));

        // A request's body as CollectionFlows.ReceiveImageAsync/ReceiveContentAsync read it: at CollectionUploadGate's rate (Kestrel
        // asked for it - a body slower is ended with a 408) and under its deadline; null for "too slow".
        private static Func<CancellationToken, Task<byte[]?>> BodyOf(HttpContext context, long mostBytes) =>
            async cancellationToken =>
            {
                // HTTP/1.x alone: Kestrel's HTTP/2 and HTTP/3 streams take no rate but none, and throw (code review, 2026-11-28 -
                // Apache speaks HTTP/1.1 to the service today; the deadline holds either way).
                if ((HttpProtocol.IsHttp11(context.Request.Protocol) || HttpProtocol.IsHttp10(context.Request.Protocol)) &&
                    context.Features.Get<Microsoft.AspNetCore.Server.Kestrel.Core.Features.IHttpMinRequestBodyDataRateFeature>() is { } rate)
                {
                    rate.MinDataRate = new Microsoft.AspNetCore.Server.Kestrel.Core.MinDataRate(CollectionUploadGate.MinimumBytesPerSecond, TimeSpan.FromSeconds(10));
                }

                try
                {
                    return await CollectionUploadGate.ReadBodyAsync(
                        context.Request.Body, context.Request.ContentLength, mostBytes, CollectionUploadGate.BodyDeadline, cancellationToken);
                }
                catch (BadHttpRequestException exception) when (exception.StatusCode == StatusCodes.Status408RequestTimeout)
                {
                    return null;
                }
            };

        private static async Task<IResult> UploadImageAsync(
            string sha256,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken) =>
            CollectionEndpoints.Result(await CollectionFlows.ReceiveImageAsync(
                CollectionEndpoints.KeyOf(context),
                CollectionEndpoints.ConnectionOf(context),
                sha256,
                CollectionEndpoints.BodyOf(context, RequestBodyLimits.CollectionImageBytes),
                CollectionEndpoints.UploadGate,
                store,
                new CollectionFiles(options.CollectionsRoot!),
                CollectionEndpoints.StorageOf(options),
                DateTimeOffset.UtcNow,
                cancellationToken));

        private static async Task<IResult> CreateAsync(
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            string? key = CollectionEndpoints.KeyOf(context);
            string? connection = CollectionEndpoints.ConnectionOf(context);

            return CollectionEndpoints.Result(await CollectionFlows.ReceiveContentAsync(
                key,
                connection,
                CollectionEndpoints.BodyOf(context, RequestBodyLimits.CollectionContentBytes),
                CollectionEndpoints.UploadGate,
                ReviewApiContract.WireSettings,
                content => CollectionFlows.CreateAsync(
                    key,
                    connection,
                    content,
                    store,
                    new CollectionFiles(options.CollectionsRoot!),
                    AccountPages.BaseUrl(options.PublicApiBaseUrl),
                    DateTimeOffset.UtcNow,
                    cancellationToken),
                cancellationToken));
        }

        private static async Task<IResult> UpdateAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            string? key = CollectionEndpoints.KeyOf(context);

            return CollectionEndpoints.Result(await CollectionFlows.ReceiveContentAsync(
                key,
                CollectionEndpoints.ConnectionOf(context),
                CollectionEndpoints.BodyOf(context, RequestBodyLimits.CollectionContentBytes),
                CollectionEndpoints.UploadGate,
                ReviewApiContract.WireSettings,
                content => CollectionFlows.UpdateAsync(
                    key,
                    id,
                    content,
                    store,
                    new CollectionFiles(options.CollectionsRoot!),
                    AccountPages.BaseUrl(options.PublicApiBaseUrl),
                    DateTimeOffset.UtcNow,
                    cancellationToken),
                cancellationToken));
        }

        private static async Task<IResult> DeleteAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            CancellationToken cancellationToken) =>
            CollectionEndpoints.Result(await CollectionFlows.DeleteAsync(
                CollectionEndpoints.KeyOf(context),
                id,
                store,
                DateTimeOffset.UtcNow,
                cancellationToken));

        // "Delete image" in CRT - the capture off the page at once, nothing else changed.
        private static async Task<IResult> RemoveImageAsync(
            string id,
            string sha256,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken) =>
            CollectionEndpoints.Result(await CollectionFlows.RemoveImageAsync(
                CollectionEndpoints.KeyOf(context),
                id,
                sha256,
                store,
                AccountPages.BaseUrl(options.PublicApiBaseUrl),
                DateTimeOffset.UtcNow,
                cancellationToken));

        // "Stop sharing" in CRT, or sharing again - a request with no body is no answer to either.
        private static async Task<IResult> SetSharingAsync(
            string id,
            CollectionSharingRequest? request,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            string? key = CollectionEndpoints.KeyOf(context);

            if (CollectionRules.IsOwnerKey(key) && request is null)
                return CollectionEndpoints.Result(CollectionOutcome.Refused(CollectionVerdict.BadRequest, "Say whether it is shared."));

            return CollectionEndpoints.Result(await CollectionFlows.SetSharedAsync(
                key,
                id,
                request?.Shared ?? false,
                store,
                AccountPages.BaseUrl(options.PublicApiBaseUrl),
                DateTimeOffset.UtcNow,
                cancellationToken));
        }

        // The collection's key, as the request carries it - null for none.
        private static string? KeyOf(HttpContext context) =>
            context.Request.Headers[CollectionRoutes.OwnerKeyHeader].ToString() is { Length: > 0 } key ? key : null;

        // The internet connection the request came from, as the day's limits count it (CollectionFlows.ConnectionOf - an IPv4
        // address, an IPv6 /56).
        private static string? ConnectionOf(HttpContext context) =>
            CollectionFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString());

        private static CollectionStorage StorageOf(ServerOptions options) =>
            new(options.CollectionsMaxStoredBytes, () => Program.FreeBytesAt(options.CollectionsRoot!), options.MinimumFreeDiskBytes);

        // ###########################################################################################
        // A verdict as HTTP - one table, so every route answers alike.
        // ###########################################################################################
        internal static IResult Result(CollectionOutcome outcome) => outcome.Verdict switch
        {
            CollectionVerdict.Created => Results.Created(outcome.Answer!.Url, outcome.Answer),
            CollectionVerdict.Removed => Results.NoContent(),
            CollectionVerdict.Done when outcome.Upload is not null => Results.Ok(outcome.Upload),
            CollectionVerdict.Done => Results.Ok(outcome.Answer),
            _ => Results.Json(new CollectionRefusalAnswer(outcome.Errors, outcome.Missing), statusCode: CollectionEndpoints.StatusOf(outcome.Verdict))
        };

        internal static int StatusOf(CollectionVerdict verdict) => verdict switch
        {
            CollectionVerdict.Unauthorized => StatusCodes.Status401Unauthorized,
            CollectionVerdict.Forbidden => StatusCodes.Status403Forbidden,
            CollectionVerdict.NotFound => StatusCodes.Status404NotFound,
            CollectionVerdict.Gone => StatusCodes.Status410Gone,
            CollectionVerdict.MissingImages => StatusCodes.Status409Conflict,
            CollectionVerdict.TooMany => StatusCodes.Status429TooManyRequests,
            CollectionVerdict.NoRoom or CollectionVerdict.Off => StatusCodes.Status503ServiceUnavailable,
            _ => StatusCodes.Status400BadRequest
        };
    }
}
