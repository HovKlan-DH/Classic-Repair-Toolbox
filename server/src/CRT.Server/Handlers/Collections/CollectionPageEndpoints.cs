using CRT.Server.Configuration;
using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Email;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Collections
{
    // ###########################################################################################
    // A SHARED COLLECTION'S PAGE ON HTTP (2026-11-26) - a rim over the flows and CollectionPages; Apache forwards
    // "/collections/" to the service, as it forwards "/account/" (INSTALLING.md).
    //
    //   GET  /collections/                                 the administrator's list of every collection (CollectionListFlows) -
    //                                                      ?page=2 a page of it, ?days=90 the chart's range; signed out, the
    //                                                      way in
    //   GET  /collections/{id}                             the page - 404 for no such collection, 410 for one deleted, saying
    //                                                      when; counted as a view (CollectionFlows.CountViewAsync).
    //                                                      ?remove=1 the administrator's question before deleting it.
    //                                                      Its owner stopped sharing it: 404 saying it is not shared at the
    //                                                      moment - but to the administrator, who sees it, said so.
    //   GET  /collections/{id}/{sha256}.png                a capture - only one the collection shows, while it is shown (to
    //                                                      this reader); {sha256}.crtrec a deep capture's recording (21.1.0)
    //   GET  /collections/{id}/download                    every capture in one ZIP ("Download all", 15.1.0) - as its pictures
    //   POST /collections/{id}/delete                      the administrator deletes the collection (step 4) - with "forGood",
    //                                                      not to be shared again (20.0.0)
    //   POST /collections/{id}/report                      "Report content": anybody reports the page to the administrators
    //                                                      (CollectionReports, 20.0.0)
    //   POST /collections/{id}/views                       "Copy link" under a deep capture being replayed: a short link to its
    //                                                      view, made by anybody reading the page (CollectionViewLinks, 23.1.0)
    //   GET  /collections/{id}/v/{code}                    that link followed: on to the page with its capture open
    //   GET  /collections/{id}/views/{code}                the link's capture and view, which the page's replay starts with
    //
    // Read by anybody with the link. The website's ONE signed-in reader is the administrator (WebSessions - the cookie, and the
    // token every form carries; owner decision, 2026-11-28, as the accounts for everybody went - the comments and the account
    // locks went with them), and a form from another website is refused before anything is read (AccountPages
    // .IsFromAnotherSite). Nothing here is counted as API usage or refused as an outdated CRT (ClientArea.Web). Every answer
    // asks search engines to keep nothing (X-Robots-Tag).
    // ###########################################################################################
    public static class CollectionPageEndpoints
    {
        public const string RobotsTag = "noindex, nofollow, noarchive";

        // ###########################################################################################
        // THE PAGES' LIMIT PER ADDRESS (code review, 2026-11-27): every picture of a page is a request that reads its collection,
        // and anybody with a link could ask for them without end. Far above a person reading - a 300-capture page is some 300
        // requests, so this is dozens of such pages an hour - and a wall to a script.
        // ###########################################################################################
        public const string RateLimitPolicy = "collection-pages";

        public const int PermitsPerAddressPerHour = 20_000;

        // Counted per household - an IPv4 address, an IPv6 /56 - as the collections' own routes are (code review, 2026-11-28,
        // Security: per single address, a script took a new address of its prefix for every picture asked for).
        public static void AddCollectionPageRateLimit(this IServiceCollection services) =>
            services.AddPerAddressRateLimit(CollectionPageEndpoints.RateLimitPolicy, CollectionPageEndpoints.PermitsPerAddressPerHour, CollectionEndpoints.PartitionOf);

        public static void MapCollectionPageEndpoints(this WebApplication app)
        {
            ArgumentNullException.ThrowIfNull(app);

            RouteGroupBuilder pages = app.MapGroup(CollectionRoutes.PagePath).RequireRateLimiting(CollectionPageEndpoints.RateLimitPolicy);

            pages.MapGet("/", CollectionPageEndpoints.ListAsync);
            pages.MapGet("/{id}", CollectionPageEndpoints.PageAsync);
            pages.MapPost("/{id}/delete", CollectionPageEndpoints.DeleteCollectionAsync).WithBodyLimit(RequestBodyLimits.FormBytes);
            pages.MapPost("/{id}/report", CollectionPageEndpoints.ReportAsync).WithBodyLimit(RequestBodyLimits.FormBytes);
            pages.MapGet("/{id}/download", CollectionPageEndpoints.DownloadAsync);
            pages.MapPost("/{id}/views", CollectionPageEndpoints.MakeViewLinkAsync).WithBodyLimit(RequestBodyLimits.FormBytes);
            pages.MapGet("/{id}/views/{code}", CollectionPageEndpoints.ViewLinkAsync);
            pages.MapGet("/{id}/v/{code}", CollectionPageEndpoints.FollowViewLinkAsync);
            pages.MapGet("/{id}/{file}", CollectionPageEndpoints.ImageAsync);
        }

        // ###########################################################################################
        // POST /collections/{id}/views - "Copy link" under a deep capture being replayed (CollectionViewLinks): the link to its view.
        // Refused from another website first, as every form here is; answered in JSON, as the page's script asks.
        // ###########################################################################################
        private static readonly CollectionViewLinkGate ViewLinkGate = new();

        private static async Task<IResult> MakeViewLinkAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            if (AccountPageEndpoints.RefuseFromAnotherSite(context, options) is IResult refused)
                return refused;

            context.Response.Headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;
            context.Response.Headers.CacheControl = "no-store";

            if (!options.IsCollectionSharingConfigured)
                return Results.Json(new { message = CollectionPageEndpoints.ViewLinkNotMade }, ReviewApiContract.WireSettings, statusCode: StatusCodes.Status503ServiceUnavailable);

            CollectionViewLinkRequest? request;

            try
            {
                request = await context.Request.ReadFromJsonAsync<CollectionViewLinkRequest>(ReviewApiContract.WireSettings, cancellationToken);
            }
            catch (Exception exception) when (exception is System.Text.Json.JsonException or InvalidOperationException or BadHttpRequestException)
            {
                request = null;
            }

            CollectionViewLinkOutcome outcome = await CollectionViewLinks.MakeAsync(
                id,
                request,
                CollectionFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString()),
                CollectionPageEndpoints.ViewLinkGate,
                store,
                DateTimeOffset.UtcNow,
                cancellationToken);

            return outcome.Verdict switch
            {
                CollectionViewLinkVerdict.Made => Results.Json(
                    new CollectionViewLinkAnswer(CollectionViewLinks.LinkOf(AccountPages.BaseUrl(options.PublicApiBaseUrl), id, outcome.Code!)),
                    ReviewApiContract.WireSettings),
                CollectionViewLinkVerdict.NotFound => Results.Json(new { message = CollectionPageEndpoints.ViewLinkNotMade }, ReviewApiContract.WireSettings, statusCode: StatusCodes.Status404NotFound),
                CollectionViewLinkVerdict.Full => Results.Json(new { message = CollectionPageEndpoints.ViewLinkNotMade }, ReviewApiContract.WireSettings, statusCode: StatusCodes.Status409Conflict),
                CollectionViewLinkVerdict.NoMoreToday => Results.Json(new { message = CollectionPageEndpoints.ViewLinkNotMade }, ReviewApiContract.WireSettings, statusCode: StatusCodes.Status429TooManyRequests),
                _ => Results.Json(new { message = CollectionPageEndpoints.ViewLinkNotMade }, ReviewApiContract.WireSettings, statusCode: StatusCodes.Status400BadRequest)
            };
        }

        // Why no link of the view was made - the script then copies the capture's own address, as "Copy link" always did.
        public const string ViewLinkNotMade = "No link to this view could be made - the link to the capture was copied instead.";

        // ###########################################################################################
        // GET /collections/{id}/views/{code} - a view link's capture and view, which the page's script replays it by.
        // ###########################################################################################
        private static async Task<IResult> ViewLinkAsync(
            string id,
            string code,
            HttpContext context,
            ICollectionStore store,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            context.Response.Headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;

            if (!options.IsCollectionSharingConfigured ||
                await CollectionViewLinks.FindAsync(id, code, store, DateTimeOffset.UtcNow, cancellationToken) is not { } found)
            {
                return Results.NotFound();
            }

            // Asked again at every view, as a picture is: its collection may be taken down meanwhile.
            context.Response.Headers.CacheControl = "no-cache";

            return Results.Json(found.Target, ReviewApiContract.WireSettings);
        }

        // ###########################################################################################
        // GET /collections/{id}/v/{code} - a view link followed: on to the page with its capture open, its code with it for the script -
        // or the page alone once its capture is gone from it. One no longer there, or of a collection nobody sees, is the page's own
        // answer: it says why.
        // ###########################################################################################
        private static async Task<IResult> FollowViewLinkAsync(
            string id,
            string code,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            if (!options.IsCollectionSharingConfigured)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotSetUp(), signedIn: false, StatusCodes.Status503ServiceUnavailable);

            string siteBaseUrl = AccountPages.BaseUrl(options.PublicApiBaseUrl);

            if (await CollectionViewLinks.FindAsync(id, code, store, DateTimeOffset.UtcNow, cancellationToken) is { } found)
            {
                context.Response.Headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;
                context.Response.Headers.CacheControl = "no-cache";

                return Results.Redirect(CollectionViewLinks.TargetOf(siteBaseUrl, id, code, found.Anchor));
            }

            return await CollectionPageEndpoints.RenderAsync(id, context, store, accounts, options, cancellationToken);
        }

        private static async Task<IResult> PageAsync(
            string id,
            string? remove,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken) =>
            await CollectionPageEndpoints.RenderAsync(
                id, context, store, accounts, options, cancellationToken,
                view => view with { RemovingCollection = remove == "1" });

        // ###########################################################################################
        // GET /collections/ - the administrator's list of every collection, or, signed out, the way in.
        // ###########################################################################################
        private static async Task<IResult> ListAsync(
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            string siteBaseUrl = AccountPages.BaseUrl(options.PublicApiBaseUrl);

            if (!options.IsCollectionSharingConfigured)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotSetUp(), signedIn: false, StatusCodes.Status503ServiceUnavailable);

            (AccountRecord? reader, string? token) = await CollectionPageEndpoints.ReaderAsync(context, accounts, options, cancellationToken);

            int asked = CollectionListFlows.PageOf(context.Request.Query["page"].ToString());
            int days = CollectionListFlows.DaysOf(context.Request.Query["days"].ToString());

            if (reader is null || token is null ||
                await CollectionListFlows.ListForAsync(reader, store, DateTimeOffset.UtcNow, cancellationToken, asked, days) is not { } page)
            {
                return CollectionPageEndpoints.Page(context, CollectionPages.ListSignedOut(siteBaseUrl), signedIn: reader is not null);
            }

            return CollectionPageEndpoints.Page(
                context,
                CollectionPages.List(
                    siteBaseUrl, new CollectionViewer(reader.Id, reader.DisplayName, reader.IsAdministrator), WebSessions.Csrf(token),
                    page.Collections, page.Page, page.HasOlder, page.Totals, page.PerDay),
                signedIn: true);
        }

        // ###########################################################################################
        // POST /collections/{id}/delete - the administrator takes a collection down (step 4; CollectionPages.RemoveCollection),
        // by CollectionFlows.DeleteFromWebAsync - the administrator's alone. Refused from another website, then the session and
        // the form's token; anybody else signed in is refused (403) with the page as it was. Done: on to the list.
        // ###########################################################################################
        private static async Task<IResult> DeleteCollectionAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            if (AccountPageEndpoints.RefuseFromAnotherSite(context, options) is IResult refused)
                return refused;

            string siteBaseUrl = AccountPages.BaseUrl(options.PublicApiBaseUrl);

            // Sharing not set up, no form acts - as the pages and every /api/collections route answer 503 then.
            if (!options.IsCollectionSharingConfigured)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotSetUp(), signedIn: false, StatusCodes.Status503ServiceUnavailable);

            IFormCollection? form = await AccountPageEndpoints.FormOf(context, cancellationToken);
            (AccountRecord? account, string? token) = await CollectionPageEndpoints.ReaderAsync(context, accounts, options, cancellationToken);

            if (account is null || token is null || !WebSessions.CsrfMatches(token, AccountPageEndpoints.Field(form, "csrf")))
                return AccountPageEndpoints.SeeOther(context, CollectionPages.SignInBackTo(siteBaseUrl, CollectionPages.PagePath(siteBaseUrl, id)));

            // "Do not allow it to be shared again" checked (CollectionPages.RemoveCollection) - a checkbox sends its value only so.
            bool forGood = AccountPageEndpoints.Field(form, "forGood") == "1";

            CollectionOutcome outcome = await CollectionFlows.DeleteFromWebAsync(account, id, forGood, store, DateTimeOffset.UtcNow, cancellationToken);

            // Deleted already, "for good" could block nothing (code review, 2026-12-07): said on a page of its own - the deleted
            // collection's own page shows no errors.
            if (outcome.Verdict == CollectionVerdict.Gone)
                return CollectionPageEndpoints.Page(context, CollectionPages.NothingBlocked(siteBaseUrl), signedIn: true, StatusCodes.Status409Conflict);

            return outcome.Verdict == CollectionVerdict.Removed
                ? AccountPageEndpoints.SeeOther(context, CollectionPages.ListPath(siteBaseUrl))
                : await CollectionPageEndpoints.RenderAsync(
                    id, context, store, accounts, options, cancellationToken,
                    view => view with { PageErrors = outcome.Errors },
                    status: CollectionEndpoints.StatusOf(outcome.Verdict));
        }

        // ###########################################################################################
        // POST /collections/{id}/report - "Report content" (CollectionReports): refused from another website first, as every form
        // here is; the collection must be one everybody sees. The reader is answered with a page of its own - thanked, or told why
        // not - never the collection's page again (a reload would only report it once more).
        // ###########################################################################################
        private static readonly CollectionReportGate ReportGate = new();

        private static async Task<IResult> ReportAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            IEmailSender mailer,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            if (AccountPageEndpoints.RefuseFromAnotherSite(context, options) is IResult refused)
                return refused;

            if (!options.IsCollectionSharingConfigured)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotSetUp(), signedIn: false, StatusCodes.Status503ServiceUnavailable);

            string siteBaseUrl = AccountPages.BaseUrl(options.PublicApiBaseUrl);

            CollectionReportOutcome outcome = await CollectionReports.ReportAsync(
                id,
                CollectionFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString()),
                CollectionPageEndpoints.ReportGate,
                store,
                accounts,
                mailer,
                siteBaseUrl,
                DateTimeOffset.UtcNow,
                context.RequestServices.GetService<ILoggerFactory>()?.CreateLogger(typeof(CollectionReports)),
                cancellationToken);

            IResult answer = outcome.Verdict switch
            {
                CollectionReportVerdict.Reported =>
                    CollectionPageEndpoints.Page(context, CollectionPages.Reported(siteBaseUrl, outcome.Collection!, toldAlready: false), signedIn: false),
                CollectionReportVerdict.ToldAlready =>
                    CollectionPageEndpoints.Page(context, CollectionPages.Reported(siteBaseUrl, outcome.Collection!, toldAlready: true), signedIn: false),
                CollectionReportVerdict.NoMoreToday =>
                    CollectionPageEndpoints.Page(context, CollectionPages.NoMoreReports(siteBaseUrl, outcome.Collection!), signedIn: false, StatusCodes.Status429TooManyRequests),
                CollectionReportVerdict.NotSent =>
                    CollectionPageEndpoints.Page(context, CollectionPages.ReportNotSent(siteBaseUrl, outcome.Collection!), signedIn: false, StatusCodes.Status503ServiceUnavailable),
                _ => CollectionPageEndpoints.Page(context, CollectionPages.NotFound(), signedIn: false, StatusCodes.Status404NotFound)
            };

            // An answer to a form is nobody's to keep.
            context.Response.Headers.CacheControl = "no-store";

            return answer;
        }

        // ###########################################################################################
        // The page as this reader sees it - `adjust` adds what they are doing (a delete asked, a refusal).
        // ###########################################################################################
        private static async Task<IResult> RenderAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken,
            Func<CollectionPageView, CollectionPageView>? adjust = null,
            int status = StatusCodes.Status200OK)
        {
            string siteBaseUrl = AccountPages.BaseUrl(options.PublicApiBaseUrl);

            if (!options.IsCollectionSharingConfigured)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotSetUp(), signedIn: false, StatusCodes.Status503ServiceUnavailable);

            // The reader is read at most once - for the page below, or first when the collection is offline for everybody else.
            (AccountRecord? Account, string? Token)? reader = null;

            async Task<(AccountRecord? Account, string? Token)> ReadReaderAsync(CancellationToken token) =>
                reader ??= await CollectionPageEndpoints.ReaderAsync(context, accounts, options, token);

            ShownCollection? shown = await CollectionFlows.FindShownToAsync(
                id, async token => (await ReadReaderAsync(token)).Account, store, DateTimeOffset.UtcNow, cancellationToken, evenIfDeleted: true);

            if (shown is null)
                return CollectionPageEndpoints.Page(context, CollectionPages.NotFound(), signedIn: false, StatusCodes.Status404NotFound);

            CollectionRecord collection = shown.Collection;

            if (collection.IsDeleted)
                return CollectionPageEndpoints.Page(context, CollectionPages.Deleted(collection), signedIn: false, StatusCodes.Status410Gone);

            // Its owner stopped sharing it, and this reader is not the administrator: only that it is not shared at the moment -
            // its link comes back once it is shared again (migration 0028). Never kept by a cache: it may be back any moment.
            if (shown.IsWithheld)
            {
                IResult withheld = CollectionPageEndpoints.Page(context, CollectionPages.SharingStopped(collection), signedIn: false, StatusCodes.Status404NotFound);
                context.Response.Headers.CacheControl = "no-store";
                return withheld;
            }

            (AccountRecord? viewer, string? csrfToken) = await ReadReaderAsync(cancellationToken);

            // One more view of it (CollectionFlows.CountsAsView says whose count) - a count the database does not take never
            // fails the page it counts.
            try
            {
                await CollectionFlows.CountViewAsync(shown, viewer, store, cancellationToken);
            }
            catch (Exception exception) when (exception is not OperationCanceledException)
            {
                context.RequestServices.GetService<ILoggerFactory>()?.CreateLogger(typeof(CollectionPageEndpoints))
                    .LogWarning(exception, "A view of collection {Id} could not be counted.", collection.Id);
            }

            var view = new CollectionPageView
            {
                Viewer = viewer is null ? null : new CollectionViewer(viewer.Id, viewer.DisplayName, viewer.IsAdministrator),
                Csrf = csrfToken is null ? null : WebSessions.Csrf(csrfToken),
                Offline = shown.Offline,
                FileUrl = CollectionFileLinks.Of(options).UrlOf
            };

            if (adjust is not null)
                view = adjust(view);

            // A large page in turn with every other large page's views, and as its bytes - the one everybody but the administrator
            // sees shared by its views a minute, named by the collection as it now is: a share or a capture taken out moves
            // UpdatedUtc (CollectionPageBuilds).
            long size = CollectionRules.ComponentInfoLengthOf(collection.Images.Select(image => image.Entry).ToList(), collection.Components ?? []);
            string? sharedAs = CollectionPageBuilds.SharedKeyOf(collection, view, status);

            byte[] page = await CollectionPageBuilds.Shared.BuildAsync(() => CollectionPages.Page(siteBaseUrl, collection, view), size, sharedAs, cancellationToken);

            return CollectionPageEndpoints.Page(context, page, viewer is not null, status);
        }

        private static async Task<IResult> ImageAsync(
            string id,
            string file,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            context.Response.Headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;

            bool recording = file.EndsWith(OscilloscopeRecording.Extension, StringComparison.Ordinal);
            string sha256 = recording || file.EndsWith(".png", StringComparison.Ordinal) ? Path.GetFileNameWithoutExtension(file) : string.Empty;

            if (!options.IsCollectionSharingConfigured || !DataTreeLayout.IsSha256(sha256))
                return Results.NotFound();

            // The administrator sees an offline collection's pictures as its page (FindShownToAsync) - the session read only then.
            ShownCollection? shown = await CollectionFlows.FindShownImageToAsync(
                id,
                sha256,
                async token => (await CollectionPageEndpoints.ReaderAsync(context, accounts, options, token)).Account,
                store,
                DateTimeOffset.UtcNow,
                cancellationToken);

            if (shown is null)
                return Results.NotFound();

            Stream? bytes = new CollectionFiles(options.CollectionsRoot!).OpenRead(sha256, recording);

            if (bytes is null)
                return Results.NotFound();

            context.Response.Headers.XContentTypeOptions = "nosniff";

            // One shown to the administrator alone is kept by nobody between them and the service. One shown to all may be
            // kept, but is ASKED FOR AGAIN at every view (code review, 2026-11-27: for an hour a picture of a collection taken
            // down was still served from caches) - its checksum the ETag, so a picture unchanged costs a 304, never its bytes.
            context.Response.Headers.CacheControl = shown.IsOffline ? "private, no-store" : "public, no-cache";

            return Results.Stream(bytes, recording ? CollectionRecording.ContentType : CollectionPng.ContentType, entityTag: new Microsoft.Net.Http.Headers.EntityTagHeaderValue($"\"{sha256}\""));
        }

        // ###########################################################################################
        // "DOWNLOAD ALL" (owner request, 2026-11-27, after the owner's capture gallery): every capture of a collection shown to this
        // reader, in one ZIP, named as the viewer's "Download" names each (CollectionDownload says how it is written).
        // ###########################################################################################
        private static async Task<IResult> DownloadAsync(
            string id,
            HttpContext context,
            ICollectionStore store,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            context.Response.Headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;

            if (!options.IsCollectionSharingConfigured)
                return Results.NotFound();

            ShownCollection? shown = await CollectionFlows.FindShownToAsync(
                id,
                async token => (await CollectionPageEndpoints.ReaderAsync(context, accounts, options, token)).Account,
                store,
                DateTimeOffset.UtcNow,
                cancellationToken);

            if (shown is null || shown.IsWithheld || shown.Collection.Images.Count == 0)
                return Results.NotFound();

            var files = new CollectionFiles(options.CollectionsRoot!);
            IReadOnlyList<CollectionDownload.Entry> entries = CollectionDownload.EntriesOf(shown.Collection);

            // ###########################################################################################
            // *** A PLACE IN THE GATE, AND THE ZIP'S BYTES HELD AGAINST THE DISK'S RESERVE (code review, 2026-12-07 - Security). ***
            // The whole ZIP is buffered - in the service's /tmp past 4 MB, as ZipArchive writes synchronously (CollectionDownload) -
            // and anybody with a link could ask for it, again and again, reading slowly: each request kept its buffer on the disk
            // the data trees share for as long as it was read. So the route holds a place while it writes and sends: so many at once
            // (DownloadGate), every byte the ZIP can take reserved and its buffer limited to that (BytesToReserve), and the reader
            // made to keep up (MinimumBytesPerSecond, SendDeadline) - or it is answered in words with a 503, the captures still one
            // click each on the page. Let go of when the response ends, however it ends.
            // ###########################################################################################
            long reserve = CollectionDownload.BytesToReserve(entries, sha => CollectionPageEndpoints.SizeOf(files, sha));
            string connection = CollectionFlows.ConnectionOf(context.Connection.RemoteIpAddress?.ToString()) ?? CollectionFlows.UnknownConnection;

            ReservedDiskGate.Entry place = CollectionPageEndpoints.DownloadGate.TryEnter(
                connection, reserve, Program.FreeBytesAt(CollectionDownload.TemporaryFolder), options.MinimumFreeDiskBytes);

            if (!place.IsEntered)
            {
                context.Response.Headers.RetryAfter = "60";

                return CollectionPageEndpoints.Page(
                    context,
                    CollectionPages.DownloadNotNow(AccountPages.BaseUrl(options.PublicApiBaseUrl), shown.Collection, place.Refusal),
                    signedIn: false,
                    StatusCodes.Status503ServiceUnavailable);
            }

            context.Response.RegisterForDispose(place);

            // HTTP/1.x alone takes a rate (CollectionEndpoints.BodyOf says why); the deadline holds either way.
            if ((HttpProtocol.IsHttp11(context.Request.Protocol) || HttpProtocol.IsHttp10(context.Request.Protocol)) &&
                context.Features.Get<Microsoft.AspNetCore.Server.Kestrel.Core.Features.IHttpMinResponseDataRateFeature>() is { } rate)
            {
                rate.MinDataRate = new Microsoft.AspNetCore.Server.Kestrel.Core.MinDataRate(
                    CollectionPageEndpoints.MinimumBytesPerSecond, TimeSpan.FromSeconds(10));
            }

            context.Response.Headers.XContentTypeOptions = "nosniff";
            context.Response.Headers.CacheControl = "private, no-store";

            return Results.Stream(
                async body =>
                {
                    using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
                    deadline.CancelAfter(CollectionPageEndpoints.SendDeadline);

                    try
                    {
                        await CollectionDownload.WriteAsync(body, entries, sha => files.OpenRead(sha), deadline.Token, mostBytes: reserve);
                    }
                    finally
                    {
                        place.Dispose();
                    }
                },
                CollectionDownload.ContentType,
                CollectionDownload.FileNameOf(shown.Collection));
        }

        // "Download all"s made at once: 4 from everybody, 1 from one internet connection (an IPv4 address, an IPv6 /56) - a ZIP is
        // some megabytes for a person, and a script asking for many at once gets the one.
        private static readonly ReservedDiskGate DownloadGate = new(total: 4, perConnection: 1);

        // How fast a ZIP must be read, and how long it may take whatever comes: a reader slower holds no place for hours. 16 KiB a
        // second is well below a slow mobile link's download; 30 minutes sends the largest collection (300 captures of at most
        // 2 MB) at some 350 KB a second, and a person's collection - some tens of captures - in seconds.
        internal const int MinimumBytesPerSecond = 16 * 1024;

        internal static readonly TimeSpan SendDeadline = TimeSpan.FromMinutes(30);

        // A stored picture's size, or null for none.
        private static long? SizeOf(CollectionFiles files, string sha256)
        {
            if (!DataTreeLayout.IsSha256(sha256))
                return null;

            try
            {
                var file = new FileInfo(files.PathOf(sha256));
                return file.Exists ? file.Length : null;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                return null;
            }
        }

        // The reader signed in on the website - the administrator alone (WebSessions.ReaderAsync).
        private static Task<(AccountRecord? Account, string? Token)> ReaderAsync(
            HttpContext context,
            IAccountStore accounts,
            ServerOptions options,
            CancellationToken cancellationToken) =>
            WebSessions.ReaderAsync(context, AccountPages.BaseUrl(options.PublicApiBaseUrl), accounts, options, DateTimeOffset.UtcNow, cancellationToken);

        // A page signed in is the reader's own: never kept by anybody between them and the service.
        private static IResult Page(HttpContext context, string html, bool signedIn, int status = StatusCodes.Status200OK)
        {
            CollectionPageEndpoints.PageHeaders(context, signedIn);

            return Results.Content(html, "text/html; charset=utf-8", System.Text.Encoding.UTF8, status);
        }

        // A page put together as its UTF-8 bytes (CollectionPageBuilds), written as such.
        private static IResult Page(HttpContext context, byte[] html, bool signedIn, int status)
        {
            CollectionPageEndpoints.PageHeaders(context, signedIn);

            return new HtmlBytes(html, status);
        }

        private sealed class HtmlBytes(byte[] html, int status) : IResult
        {
            public Task ExecuteAsync(HttpContext httpContext)
            {
                httpContext.Response.StatusCode = status;
                httpContext.Response.ContentType = "text/html; charset=utf-8";
                httpContext.Response.ContentLength = html.Length;

                return httpContext.Response.Body.WriteAsync(html, httpContext.RequestAborted).AsTask();
            }
        }

        private static void PageHeaders(HttpContext context, bool signedIn)
        {
            IHeaderDictionary headers = context.Response.Headers;

            headers.ContentSecurityPolicy = CollectionPages.ContentSecurityPolicy();
            headers.XContentTypeOptions = "nosniff";
            headers.XFrameOptions = "DENY";
            headers["Referrer-Policy"] = AccountPages.ReferrerPolicy;
            headers["X-Robots-Tag"] = CollectionPageEndpoints.RobotsTag;
            // A page that writes the session's cookie is the reader's own however it came out - a 404 for a signed-in reader too
            // (code review, 2026-11-27, Security: "no-cache" let a shared cache keep the token).
            headers.CacheControl = signedIn || headers.SetCookie.Count > 0 ? "private, no-store" : "no-cache";
        }
    }
}
