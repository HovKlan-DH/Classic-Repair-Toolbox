using CRT;
using Handlers.DataHandling;
using Handlers.OnlineHandling;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Security.Cryptography;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace Handlers.Online
{
    // ###########################################################################################
    // Talks to CRT.Server's submission endpoints: hash the files, send the manifest, upload what
    // the server lacks, finalise.
    //
    // AN I/O BOUNDARY, deliberately untested, the same as OnlineServices' network half and
    // ScopeScpiClient. Every DECISION it makes lives elsewhere and is unit tested:
    // SubmissionManifestBuilder decides what goes in the manifest, SubmissionRetryPolicy decides
    // whether a failure is worth another attempt, SubmissionProgress decides what the user is
    // told. What is left here is HttpClient and SHA256.
    //
    // *** NOTHING HERE RUNS ON THE UI THREAD. *** Hashing a 76 MB board and uploading it are both
    // long operations, and "do not let submission block the UI" is a named trap in
    // NewContributeStrategy.md. Every method is async throughout and takes a CancellationToken
    // that is honoured, so Cancel means cancelled rather than "stop reporting progress".
    //
    // THE CAPABILITY TOKEN IS THE WHOLE AUTHORISATION MODEL. Contributing needs no account, so the
    // token returned by Create is what proves this client owns the submission. It is held in
    // memory for the duration and handed back to the caller so a submission can be resumed after a
    // restart - losing it means the submission can never be finished.
    // ###########################################################################################
    public sealed class SubmissionClient
    {
        // The header carrying the capability token. A header rather than a query parameter because
        // query strings are written to access logs by default on most web servers, and this value
        // authorises writing to a submission.
        private const string TokenHeader = SubmissionFormat.UploadTokenHeader;

        // Chunked so a dropped connection loses at most this much, and so progress moves visibly
        // rather than jumping per file. The size lives in the shared contract because the server
        // caps each chunk request's body from it - see SubmissionFormat.UploadChunkBytes.
        private const int ChunkBytes = SubmissionFormat.UploadChunkBytes;

        private readonly string thisBaseUrl;

        public SubmissionClient(string? baseUrl = null)
        {
            this.thisBaseUrl = (baseUrl ?? AppConfig.ContributionServerBaseUrl).TrimEnd('/');
        }

        // ###########################################################################################
        // Hashes every file the manifest will reference.
        //
        // STREAMED, never loaded whole: a board scan is tens of megabytes and the shipped C64
        // board is 76 MB across 1100 files. "Never load a whole board into memory" is stated
        // outright in the strategy document's performance note, and SHA256.HashDataAsync over a
        // FileStream is the cheap way to honour it.
        //
        // A file that cannot be read is REPORTED rather than throwing, because one unreadable file
        // out of 1100 should produce a message naming it, not a failed submission naming nothing.
        //
        // `boardIdentity` (2026-10-25): the board the files are the board's names for - a CRT 4.0
        // board names its files, found as SubmissionFileLocator finds them.
        // ###########################################################################################
        public static async Task<FileHashResult> HashFilesAsync(
            string dataRoot,
            string draftBoardFolder,
            IReadOnlyList<string> relativePaths,
            IProgress<SubmissionProgress>? progress = null,
            CancellationToken cancellationToken = default,
            string? boardIdentity = null)
        {
            ArgumentNullException.ThrowIfNull(relativePaths);

            var hashes = new Dictionary<string, SubmissionFileInfo>(StringComparer.Ordinal);
            var problems = new Dictionary<string, string>(StringComparer.Ordinal);

            int done = 0;

            foreach (string relative in relativePaths)
            {
                cancellationToken.ThrowIfCancellationRequested();

                progress?.Report(new SubmissionProgress(
                    SubmissionPhase.Hashing, done, relativePaths.Count, 0, 0, relative));

                // TWO ROOTS, not one - see SubmissionFileLocator. A draft over a published board
                // references officially published files (under Data/) and drafted ones (under the
                // draft's own Files/ folder) in the same submission, so resolving against a single
                // root reports most of a real board as missing.
                //
                // The path came from the app's own board data rather than over the network, but it
                // is still checked: a hand-edited spreadsheet is untrusted input too, and this is
                // the one place the app turns a stored string into a file read.
                if (!SubmissionFileLocator.TryLocate(
                        dataRoot, draftBoardFolder, relative, out string absolute, out string reason, boardIdentity))
                {
                    // A recording need not be on this computer ("Download oscilloscope recordings"): one the board file lists is
                    // the board's, and the server has its bytes - sent by its checksum, as the checks found it (DiskFileLookup).
                    if (OscilloscopeRecording.IsRecording(relative) &&
                        SubmissionClient.ListedFile(dataRoot, draftBoardFolder, boardIdentity, relative) is { } listed)
                    {
                        hashes[relative] = new SubmissionFileInfo(listed.Sha256, listed.Size);
                        done++;
                        continue;
                    }

                    problems[relative] = $"[{relative}] cannot be used: {reason}";
                    done++;
                    continue;
                }

                try
                {
                    var info = new FileInfo(absolute);

                    // ###########################################################################################
                    // *** A FILE OF NO BYTES STOPS HERE (owner decision, 2026-11-02: "Refuse empty files"). ***
                    // Said per file in the Submit dialog, in the server's words (SubmissionFileRules), before
                    // anything is sent - never as a refusal after an upload began.
                    // ###########################################################################################
                    if (info.Length == 0)
                    {
                        problems[relative] = SubmissionFileRules.EmptyFileMessage(relative);
                        done++;
                        continue;
                    }

                    // *** REMEMBERED BY LENGTH AND WRITE TIME (code review, 2026-10-13). *** A re-send
                    // of a large board re-read every published picture to learn hashes that had not
                    // changed since the last send or sync (the C64: 1,100 files, 76 MB). The draft's
                    // own fingerprint keeps the same cache, so one read serves both. The server
                    // verifies every byte it receives against the hash, so a file changed under an
                    // unchanged stamp is refused there, never published wrong.
                    string hash = await Task.Run(() => DraftFingerprint.CachedFileHash(absolute), cancellationToken);

                    hashes[relative] = new SubmissionFileInfo(hash.ToLowerInvariant(), info.Length);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    problems[relative] = $"[{relative}] could not be read: {ex.Message}";
                }

                done++;
            }

            return new FileHashResult(hashes, problems);
        }

        // What the draft's board file, else the published board's, lists under a name - null for neither.
        private static BoardDocument.StoredFileRow? ListedFile(string dataRoot, string draftBoardFolder, string? boardIdentity, string name)
        {
            string draft = string.IsNullOrWhiteSpace(draftBoardFolder) ? string.Empty : Path.Combine(draftBoardFolder, DataTreeLayout.BoardFileName);

            string boardFile = draft.Length > 0 && File.Exists(draft)
                ? draft
                : string.IsNullOrWhiteSpace(boardIdentity) ? string.Empty : DraftBoardSource.PublishedPathOf(dataRoot, boardIdentity);

            return DraftFiles.ListedIn(boardFile) is { } listed &&
                   listed.TryGetValue(BoardFileNames.Normalise(name), out BoardDocument.StoredFileRow? file) &&
                   DataTreeLayout.IsSha256(file.Sha256) && file.Size > 0
                ? file
                : null;
        }

        // ###########################################################################################
        // Step 1 and 2: send the manifest, get back the token and what to upload.
        //
        // `bearerToken` is a signed-in MAINTAINER's session (owner request, 2026-10-01: "When I am
        // a maintainer, and I have logged in, then I want to use that email address everywhere").
        // The server honours it on this one call - the submission is then the account's, its
        // address verified (SubmissionEndpoints.CreateAsync) - and the uploads and the finalise
        // stay on the submission's own capability token. Null for every ordinary contributor.
        // ###########################################################################################
        public async Task<HashNegotiationResponse> CreateAsync(
            SubmissionManifest manifest,
            CancellationToken cancellationToken = default,
            string? bearerToken = null)
        {
            ArgumentNullException.ThrowIfNull(manifest);

            using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.SubmissionRequestTimeout);

            using HttpRequestMessage request = SubmissionClient.BuildCreateRequest(this.thisBaseUrl, manifest, bearerToken);

            using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

            if (!response.IsSuccessStatusCode)
            {
                string body = await response.Content.ReadAsStringAsync(cancellationToken);

                SubmissionClient.SignalIfOutdated((int)response.StatusCode, body);

                throw new SubmissionRejectedException(
                    (int)response.StatusCode,
                    SubmissionClient.ExtractFindings(body),
                    SubmissionClient.RefusalMessage(body, $"The server refused the submission ({(int)response.StatusCode})."));
            }

            HashNegotiationResponse? negotiation =
                await SubmissionClient.TryReadAnswerAsync<HashNegotiationResponse>(response, cancellationToken);

            return negotiation
                ?? throw new SubmissionRejectedException(0, [], SubmissionClient.UnreadableReply);
        }

        // ###########################################################################################
        // AN OSCILLOSCOPE MODEL OF THE USER'S OWN, SENT IN FOR EVERYBODY (CRT 4.0 step 5 - the
        // Oscilloscope tab's "Submit this model"; the server's OscilloscopeModelFlows). One request,
        // nothing to upload. Signed in on the Maintainer tab, it goes with the account (bearerToken),
        // as a board submission does. Never throws for the server or the network: what kept it from
        // going in is said in Problems - the server's own sentences when it refused it.
        // ###########################################################################################
        public async Task<OscilloscopeModelSendOutcome> SubmitOscilloscopeModelAsync(
            OscilloscopeModelSubmissionRequest model,
            CancellationToken cancellationToken = default,
            string? bearerToken = null)
        {
            ArgumentNullException.ThrowIfNull(model);

            try
            {
                using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.SubmissionRequestTimeout);
                using HttpRequestMessage request = SubmissionClient.BuildOscilloscopeModelRequest(this.thisBaseUrl, model, bearerToken);
                using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

                if (!response.IsSuccessStatusCode)
                {
                    string body = await response.Content.ReadAsStringAsync(cancellationToken);

                    if (SubmissionClient.SignalIfOutdated((int)response.StatusCode, body) is string outdated)
                    {
                        return new OscilloscopeModelSendOutcome(null, [outdated]);
                    }

                    IReadOnlyList<string> problems = SubmissionClient.ReadProblems(body);

                    return new OscilloscopeModelSendOutcome(
                        null,
                        problems.Count > 0
                            ? problems
                            : [SubmissionClient.RefusalMessage(body, $"The server refused the model ({(int)response.StatusCode}).")]);
                }

                OscilloscopeModelSubmissionAnswer? answer =
                    await SubmissionClient.TryReadAnswerAsync<OscilloscopeModelSubmissionAnswer>(response, cancellationToken);

                return answer is null
                    ? new OscilloscopeModelSendOutcome(null, [SubmissionClient.UnreadableModelReply])
                    : new OscilloscopeModelSendOutcome(answer, []);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                throw;
            }
            catch (TaskCanceledException)
            {
                return new OscilloscopeModelSendOutcome(null, ["The server did not answer in time - try again in a moment. Your model is unchanged."]);
            }
            catch (HttpRequestException ex)
            {
                return new OscilloscopeModelSendOutcome(null, [$"The server could not be reached ({ex.Message}). Your model is unchanged."]);
            }
        }

        internal const string UnreadableModelReply =
            "The server's reply could not be read. If your network asks you to sign in first (as in a hotel or a cafe), " +
            "open a web page, sign in, and send again - your model is unchanged.";

        // The model's request, apart from sending it so a test can read what goes out: the record as
        // the review API's JSON (ReviewApiContract.WireSettings - the server's own), the
        // Authorization header only with a token.
        internal static HttpRequestMessage BuildOscilloscopeModelRequest(string baseUrl, OscilloscopeModelSubmissionRequest model, string? bearerToken)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, $"{baseUrl.TrimEnd('/')}/submissions/oscilloscope-models")
            {
                Content = JsonContent.Create(model, options: ReviewApiContract.WireSettings)
            };

            if (!string.IsNullOrWhiteSpace(bearerToken))
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken.Trim());

            return request;
        }

        // The sentences of a refusal's { "errors": [ "..." ] } - the oscilloscope model route's shape.
        // Anything else is none, and never throws: JSON that is not an object (a proxy's answer) made
        // TryGetProperty throw out of a send that answers every failure in words (code review,
        // 2026-10-29).
        internal static IReadOnlyList<string> ReadProblems(string body)
        {
            try
            {
                using JsonDocument document = JsonDocument.Parse(body);

                if (document.RootElement.ValueKind != JsonValueKind.Object ||
                    !document.RootElement.TryGetProperty("errors", out JsonElement errors) ||
                    errors.ValueKind != JsonValueKind.Array)
                {
                    return [];
                }

                return errors.EnumerateArray()
                    .Where(error => error.ValueKind == JsonValueKind.String)
                    .Select(error => error.GetString() ?? string.Empty)
                    .Where(error => error.Length > 0)
                    .ToList();
            }
            catch (JsonException)
            {
                return [];
            }
        }

        // ###########################################################################################
        // A SUCCESSFUL ANSWER'S BODY, OR NULL WHEN IT IS NOT THE JSON IT SHOULD BE (code review,
        // 2026-10-13). A network that asks you to sign in first - a hotel's or a cafe's "captive
        // portal" - answers every request 200 with an HTML page. ReadFromJsonAsync threw a
        // JsonException out of the Submit dialog, which caught only network failures, and App's
        // dispatcher handler let that crash CRT. Read as text and parsed with the web defaults
        // ReadFromJsonAsync used; anything unreadable is null, which every caller turns into
        // UnreadableReply (create and finalise) or "could not be reached" (the status check).
        // ###########################################################################################
        internal static async Task<T?> TryReadAnswerAsync<T>(HttpResponseMessage response, CancellationToken cancellationToken = default)
            where T : class
        {
            ArgumentNullException.ThrowIfNull(response);

            try
            {
                string body = await response.Content.ReadAsStringAsync(cancellationToken);
                return JsonSerializer.Deserialize<T>(body, SubmissionClient.AnswerJson);
            }
            catch (Exception ex) when (ex is JsonException or NotSupportedException or InvalidOperationException)
            {
                return null;
            }
        }

        private static readonly JsonSerializerOptions AnswerJson = new(JsonSerializerDefaults.Web);

        // What the contributor reads when the server's answer is not one CRT can read.
        internal const string UnreadableReply =
            "The server's reply could not be read. If your network asks you to sign in first (as in a hotel or " +
            "a cafe), open a web page, sign in, and send again - nothing has been lost, and your draft is unchanged.";

        // ###########################################################################################
        // The create request, apart from sending it so a test can read what goes out. The manifest
        // as JSON (the same web defaults PostAsJsonAsync used), and the Authorization header ONLY
        // with a token - an ordinary contributor's submission carries none at all.
        // ###########################################################################################
        internal static HttpRequestMessage BuildCreateRequest(string baseUrl, SubmissionManifest manifest, string? bearerToken)
        {
            var request = new HttpRequestMessage(HttpMethod.Post, $"{baseUrl.TrimEnd('/')}/submissions")
            {
                Content = JsonContent.Create(manifest)
            };

            if (!string.IsNullOrWhiteSpace(bearerToken))
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken.Trim());

            return request;
        }

        // ###########################################################################################
        // Step 3: upload one blob, resuming from wherever the server says it already has.
        //
        // ASKS THE SERVER WHERE TO RESUME rather than assuming zero. That is what makes resumption
        // survive a client restart and not merely a retry within one session - the offset lives on
        // the server, where it cannot disagree with the bytes on disk.
        // ###########################################################################################
        public async Task UploadBlobAsync(
            long submissionId,
            string uploadToken,
            string hash,
            string absolutePath,
            IProgress<SubmissionProgress>? progress = null,
            SubmissionProgress? overall = null,
            CancellationToken cancellationToken = default)
        {
            using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.SubmissionUploadTimeout);

            await this.UploadBlobAsync(http, submissionId, uploadToken, hash, absolutePath, progress, overall, cancellationToken);
        }

        // The same over the client given - a test's answers in memory (test rule 6).
        internal async Task UploadBlobAsync(
            HttpClient http,
            long submissionId,
            string uploadToken,
            string hash,
            string absolutePath,
            IProgress<SubmissionProgress>? progress = null,
            SubmissionProgress? overall = null,
            CancellationToken cancellationToken = default)
        {
            long offset = await this.GetResumeOffsetAsync(http, submissionId, uploadToken, hash, cancellationToken);

            await using FileStream source = new(
                absolutePath, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);

            // ###########################################################################################
            // *** EMPTIED SINCE IT WAS HASHED (owner decision, 2026-11-02: "Refuse empty files"). *** A
            // file of no bytes never gets this far (HashFilesAsync), so one that does has just lost its
            // bytes. Said for what it is: with nothing sent, finalise answered "has not finished
            // uploading" on every retry.
            // ###########################################################################################
            if (source.Length == 0)
            {
                throw new SubmissionRejectedException(0, [], SubmissionFileRules.EmptyFileMessage(Path.GetFileName(absolutePath)));
            }

            if (offset > 0 && offset <= source.Length)
                source.Seek(offset, SeekOrigin.Begin);

            byte[] buffer = new byte[SubmissionClient.ChunkBytes];

            while (offset < source.Length)
            {
                cancellationToken.ThrowIfCancellationRequested();

                int read = await source.ReadAsync(buffer, cancellationToken);

                if (read <= 0)
                    break;

                int attempts = 0;

                while (true)
                {
                    try
                    {
                        using var content = new ByteArrayContent(buffer, 0, read);

                        using var request = new HttpRequestMessage(
                            HttpMethod.Put,
                            $"{this.thisBaseUrl}/submissions/{submissionId}/blobs/{hash}?offset={offset}")
                        {
                            Content = content
                        };

                        request.Headers.Add(SubmissionClient.TokenHeader, uploadToken);

                        using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

                        if (response.IsSuccessStatusCode)
                            break;

                        // 416 means the two sides disagree about how much arrived. Re-ask and
                        // continue from there rather than retrying the same wrong offset - this is
                        // a RESUME, not a failure, which is why SubmissionRetryPolicy excludes it.
                        if ((int)response.StatusCode == 416)
                        {
                            offset = await this.GetResumeOffsetAsync(
                                http, submissionId, uploadToken, hash, cancellationToken);

                            source.Seek(offset, SeekOrigin.Begin);
                            read = 0;
                            break;
                        }

                        if (!SubmissionRetryPolicy.ShouldRetry((int)response.StatusCode, attempts))
                        {
                            string body = await response.Content.ReadAsStringAsync(cancellationToken);

                            ApiRefusal refusal = ApiRefusal.Read(body);

                            SubmissionClient.SignalIfOutdated((int)response.StatusCode, body);

                            // "Update CRT" stands on its own; any other refusal names the file.
                            throw new SubmissionRejectedException(
                                (int)response.StatusCode, [],
                                refusal.IsClientOutdated && refusal.Message is not null
                                    ? refusal.Message
                                    : $"Uploading [{Path.GetFileName(absolutePath)}] failed: {refusal.Message ?? body}");
                        }

                        attempts++;
                        await Task.Delay(SubmissionRetryPolicy.DelayBefore(attempts), cancellationToken);
                    }
                    catch (HttpRequestException) when (SubmissionRetryPolicy.ShouldRetry(null, attempts))
                    {
                        attempts++;
                        await Task.Delay(SubmissionRetryPolicy.DelayBefore(attempts), cancellationToken);
                    }
                }

                offset += read;

                if (progress is not null && overall is not null)
                {
                    progress.Report(overall with
                    {
                        BytesDone = overall.BytesDone + offset,
                        CurrentFile = Path.GetFileName(absolutePath)
                    });
                }
            }
        }

        // ###########################################################################################
        // Finalise. The answer says whether it was queued for review or rejected, and why.
        // ###########################################################################################
        public async Task<SubmissionResult> FinaliseAsync(
            long submissionId,
            string uploadToken,
            CancellationToken cancellationToken = default)
        {
            using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.SubmissionRequestTimeout);

            using var request = new HttpRequestMessage(
                HttpMethod.Post, $"{this.thisBaseUrl}/submissions/{submissionId}/finalise");

            request.Headers.Add(SubmissionClient.TokenHeader, uploadToken);

            using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

            if (!response.IsSuccessStatusCode)
            {
                string body = await response.Content.ReadAsStringAsync(cancellationToken);

                SubmissionClient.SignalIfOutdated((int)response.StatusCode, body);

                throw new SubmissionRejectedException(
                    (int)response.StatusCode,
                    SubmissionClient.ExtractFindings(body),
                    SubmissionClient.RefusalMessage(body, $"The server could not finish the submission ({(int)response.StatusCode})."));
            }

            SubmissionResult? result =
                await SubmissionClient.TryReadAnswerAsync<SubmissionResult>(response, cancellationToken);

            return result
                ?? throw new SubmissionRejectedException(0, [], SubmissionClient.UnreadableReply);
        }

        // ###########################################################################################
        // THE CONTRIBUTOR DISCARDED THEIR DRAFT (owner request, 2026-09-28) - tells the server, for
        // one submission, proving ownership with its token exactly as the status check does. See
        // CRT.Data's DraftDiscardContract for the route and for what each answer means.
        //
        // Returns the HTTP status, or null when no answer came at all (no network, a timeout) - the
        // caller asks DraftDiscardContract.DeliveryFor whether that finishes the notice.
        // ###########################################################################################
        public async Task<int?> ReportDraftDiscardedAsync(
            long submissionId,
            string uploadToken,
            CancellationToken cancellationToken = default)
        {
            try
            {
                using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.ApiTimeout);

                using var request = new HttpRequestMessage(
                    HttpMethod.Post, $"{this.thisBaseUrl}/{DraftDiscardContract.PathUnderApi(submissionId)}");

                request.Headers.Add(SubmissionClient.TokenHeader, uploadToken);

                using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

                return await SubmissionClient.ReadDiscardAnswerAsync(response, cancellationToken);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                throw;
            }
            catch (Exception ex) when (ex is HttpRequestException or IOException or TaskCanceledException)
            {
                // No answer: tried again at the next launch.
                return null;
            }
        }

        // ###########################################################################################
        // The discard notice's answer: its status - and, when the answer is "update CRT", the rest of
        // CRT told so, as at every other refusal this client reads (code review, 2026-10-09: the
        // route is gated, and a 426 here covered nothing - at a launch whose only request this was,
        // the Drafts tab stayed open until something else happened to be refused).
        // ###########################################################################################
        internal static async Task<int> ReadDiscardAnswerAsync(HttpResponseMessage response, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(response);

            if (!response.IsSuccessStatusCode)
                SubmissionClient.SignalIfOutdated((int)response.StatusCode, await response.Content.ReadAsStringAsync(cancellationToken));

            return (int)response.StatusCode;
        }

        // ###########################################################################################
        // What the server currently says about one already-sent submission (Phase 4, task 6).
        //
        // Returns null rather than throwing when the answer cannot be had - offline, a timeout, or
        // any other refusal. The "my submissions" view calls this once per row, and one unreachable
        // row must not fail the whole refresh; a null simply leaves that row showing its last known
        // state, which is exactly what the cached value in the receipt is for.
        //
        // *** TWO ANSWERS THROW INSTEAD, BECAUSE THE SERVER DID ANSWER (code review, 2026-10-04). ***
        //   - 404 throws SubmissionNotFoundException: the server does not know the submission (or
        //     it is not this token's - deliberately indistinguishable, so the id space cannot be
        //     walked). It was deleted with its board or by a reset of the contribution data, and
        //     every caller marks the receipt (SubmissionReceiptStore.NoteNotFound), which CRT then
        //     shows as "No longer on the server" - never as "could not be reached".
        //   - "update CRT" throws ClientOutdatedException, carrying the server's words.
        // A caller handling only the null would count both as an unreachable server.
        // ###########################################################################################
        public async Task<SubmissionStatus?> GetStatusAsync(
            long submissionId,
            string uploadToken,
            CancellationToken cancellationToken = default)
        {
            try
            {
                using HttpClient http = SubmissionClient.CreateHttpClient(AppConfig.ApiTimeout);

                using var request = new HttpRequestMessage(
                    HttpMethod.Get, $"{this.thisBaseUrl}/submissions/{submissionId}");

                request.Headers.Add(SubmissionClient.TokenHeader, uploadToken);

                using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

                // Not "unreachable": the server answered, and does not know it - deleted with its
                // board, for one. Said apart so the minute check stops asking (code review,
                // 2026-10-04; SubmissionStatusRefresh).
                if (response.StatusCode == System.Net.HttpStatusCode.NotFound)
                    throw new SubmissionNotFoundException(submissionId);

                if (!response.IsSuccessStatusCode)
                {
                    // Not "unreachable" either: the server answered "update CRT" (code review,
                    // 2026-10-04). Swallowed as null, every receipt froze and nothing said why.
                    string body = await response.Content.ReadAsStringAsync(cancellationToken);

                    if (SubmissionClient.SignalIfOutdated((int)response.StatusCode, body) is string outdated)
                        throw new ClientOutdatedException(outdated);

                    return null;
                }

                return await SubmissionClient.TryReadAnswerAsync<SubmissionStatus>(response, cancellationToken);
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                // The CALLER cancelled (the window closed, or a newer refresh superseded this one).
                // That is not a failed lookup and must not be reported as one, so it propagates -
                // swallowing it here would make a closing window look like an offline server.
                // Checked against the token rather than caught blind, because HttpClient also
                // raises this for its own TIMEOUT, which IS a failed lookup and falls through to
                // the handler below.
                throw;
            }
            catch (Exception ex) when (ex is HttpRequestException or IOException or JsonException or TaskCanceledException)
            {
                // Deliberately quiet: this runs per row on a view the user opened to read, and a
                // log line per unreachable submission every time they open it is noise, not
                // diagnosis. The row says "last checked" and the user can see it did not move.
                return null;
            }
        }

        // ###########################################################################################
        // How much of this blob the server already holds.
        //
        // A failure here is answered with 0 rather than thrown: the worst case is re-uploading
        // bytes the server already had, which is wasteful but correct. Failing the whole submission
        // because a progress query did not answer would be the wrong trade. An "update CRT" answer
        // (426) is no exception: the chunk sent next meets the same answer, and its refusal shows
        // the server's words (UploadBlobAsync).
        // ###########################################################################################
        private async Task<long> GetResumeOffsetAsync(
            HttpClient http,
            long submissionId,
            string uploadToken,
            string hash,
            CancellationToken cancellationToken)
        {
            try
            {
                using var request = new HttpRequestMessage(
                    HttpMethod.Get, $"{this.thisBaseUrl}/submissions/{submissionId}/blobs/{hash}");

                request.Headers.Add(SubmissionClient.TokenHeader, uploadToken);

                using HttpResponseMessage response = await http.SendAsync(request, cancellationToken);

                if (!response.IsSuccessStatusCode)
                    return 0;

                return SubmissionClient.ReadUploaded(await response.Content.ReadAsStringAsync(cancellationToken));
            }
            catch (Exception ex) when (ex is HttpRequestException or JsonException or TaskCanceledException)
            {
                return 0;
            }
        }

        // ###########################################################################################
        // *** EVERY REQUEST NAMES THE CRT THAT SENT IT (2026-10-04). *** "CRT <version>", CRT's one
        // definition (OnlineServices.VersionForServer) - the same the check-in, the board views and
        // the review API send. It is how the server tells an installed CRT too old for a changed
        // API to update, in words, instead of failing it unreadably (CRT.Data's
        // ClientVersionContract); without it every submission arrived nameless and could only be
        // let through. Internal so a test can read it without a network.
        // ###########################################################################################
        internal static HttpClient CreateHttpClient(TimeSpan timeout)
        {
            var http = new HttpClient { Timeout = timeout };
            http.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", OnlineServices.VersionForServer);

            // And the API revision it was built for, so a server that has moved on says "update CRT".
            OnlineServices.NameApiRevision(http);
            return http;
        }

        // ###########################################################################################
        // The sentence a refusal is shown with: the server's own when it wrote one - an "update CRT"
        // answer among them - else `fallback`. A refusal a newer server invents must still reach the
        // contributor in words, not as a bare status code.
        // ###########################################################################################
        internal static string RefusalMessage(string? body, string fallback) =>
            ApiRefusal.Read(body).Message ?? fallback;

        // ###########################################################################################
        // The server's "update CRT" sentence when an answer is one - HTTP 426, or a body carrying
        // CRT.Data's ClientOutdatedAnswer code - else null. A 426 without the server's words still
        // gets CRT's own (ClientOutdatedException.FallbackMessage).
        // ###########################################################################################
        internal static string? OutdatedMessage(int statusCode, string? body)
        {
            ApiRefusal refusal = ApiRefusal.Read(body);

            if (statusCode != (int)System.Net.HttpStatusCode.UpgradeRequired && !refusal.IsClientOutdated)
                return null;

            return refusal.Message ?? ClientOutdatedException.FallbackMessage;
        }

        // ###########################################################################################
        // OutdatedMessage, and - when the answer IS "update CRT" - tells the rest of CRT so
        // (ApiOutdatedSignal; owner request, 2026-10-09): the Drafts tab is then covered until CRT
        // is updated (Main.UpdateRequired.cs). Called at every refusal this client reads.
        // ###########################################################################################
        internal static string? SignalIfOutdated(int statusCode, string? body)
        {
            if (SubmissionClient.OutdatedMessage(statusCode, body) is not string outdated)
                return null;

            ApiOutdatedSignal.Raise(AppUpdateArea.Drafts, outdated);
            return outdated;
        }

        // How much of a blob the server holds, out of its BlobUploadAnswer - 0 when not said. Throws
        // JsonException on a body that is not JSON, which the resume query answers with 0 too.
        // ### And 0 for JSON that is no object or no whole count of bytes (code review, 2026-12-07): TryGetProperty and
        // GetInt64 threw InvalidOperationException and FormatException, which the resume query does not catch, and the
        // upload ended where it should start from the beginning.
        internal static long ReadUploaded(string json)
        {
            using JsonDocument document = JsonDocument.Parse(json);

            return document.RootElement.ValueKind == JsonValueKind.Object &&
                   document.RootElement.TryGetProperty("uploaded", out JsonElement uploaded) &&
                   uploaded.ValueKind == JsonValueKind.Number &&
                   uploaded.TryGetInt64(out long count) &&
                   count > 0
                ? count
                : 0;
        }

        // The server answers a refusal with { "errors": [ ... ] }. Pulling the findings out lets
        // the UI show what is actually wrong rather than a status code.
        // ### JSON that is not an object - a proxy's answer - has none (code review, 2026-12-07): TryGetProperty threw out of
        // the send, and the refusal lost the server's words. As ReadProblems reads.
        internal static IReadOnlyList<ValidationFinding> ExtractFindings(string body)
        {
            try
            {
                using JsonDocument document = JsonDocument.Parse(body);

                if (document.RootElement.ValueKind != JsonValueKind.Object ||
                    !document.RootElement.TryGetProperty("errors", out JsonElement errors) ||
                    errors.ValueKind != JsonValueKind.Array)
                    return [];

                return JsonSerializer.Deserialize<List<ValidationFinding>>(
                    errors.GetRawText(),
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true }) ?? [];
            }
            catch (JsonException)
            {
                return [];
            }
        }
    }

    // What sending an oscilloscope model in came to: the server's answer, or why it did not go.
    public sealed record OscilloscopeModelSendOutcome(OscilloscopeModelSubmissionAnswer? Answer, IReadOnlyList<string> Problems);

    // ###########################################################################################
    // The hashes, plus anything that could not be hashed - by the path it is about, each sentence
    // naming the file, because one unreadable file out of 1100 must produce a message the
    // contributor can act on.
    // ###########################################################################################
    public sealed record FileHashResult(
        IReadOnlyDictionary<string, SubmissionFileInfo> Hashes,
        IReadOnlyDictionary<string, string> Problems);

    // ###########################################################################################
    // The server refused something. Findings are present when the refusal was about the data
    // rather than the request.
    // ###########################################################################################
    public sealed class SubmissionRejectedException : Exception
    {
        public SubmissionRejectedException(
            int statusCode,
            IReadOnlyList<ValidationFinding> findings,
            string message)
            : base(message)
        {
            this.StatusCode = statusCode;
            this.Findings = findings;
        }

        public int StatusCode { get; }

        public IReadOnlyList<ValidationFinding> Findings { get; }
    }

    // ###########################################################################################
    // The server answered a status question with HTTP 404: it does not know this submission (code
    // review, 2026-10-04). Thrown by GetStatusAsync rather than answered as null, which means
    // "could not be reached" - the two are handled apart by SubmissionStatusRefresh.
    // ###########################################################################################
    public sealed class SubmissionNotFoundException : Exception
    {
        public SubmissionNotFoundException(long submissionId)
            : base($"The server does not know submission {submissionId}.")
        {
            this.SubmissionId = submissionId;
        }

        public long SubmissionId { get; }
    }

    // ###########################################################################################
    // The server answered a status question with "update CRT" - HTTP 426, CRT.Data's
    // ClientOutdatedAnswer (code review, 2026-10-04). Thrown by GetStatusAsync with the server's own
    // sentence as its Message, so the contributor is TOLD to update rather than left with receipts
    // that silently never move ("Installed CRTs keep working", CLAUDE.md).
    // ###########################################################################################
    public sealed class ClientOutdatedException : Exception
    {
        // For a 426 that carries no words of its own.
        public const string FallbackMessage =
            "This CRT was made for an older version of the server - please update CRT to the newest version.";

        public ClientOutdatedException(string message)
            : base(message)
        {
        }
    }
}
