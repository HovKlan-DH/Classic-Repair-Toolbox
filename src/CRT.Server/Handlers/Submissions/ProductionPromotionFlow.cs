using System.Collections.Concurrent;
using CRT.Server.Configuration;
using CRT.Server.Handlers.Accounts;
using Handlers.DataHandling;

namespace CRT.Server.Handlers.Submissions
{
    // ###########################################################################################
    // PUBLISHING A BOARD FROM BETA TO PRODUCTION (owner request, 2026-09-25): "first
    // published to BETA and then it is published to the real production. The maintainer is still
    // allowed to do this, but only after he has checked that the data looks correct in BETA."
    //
    // A COORDINATOR, like ApprovePublishFlow: ProductionPromotionPlan decides what is copied,
    // ProductionPromoter copies it, ReviewAuthority decides who may. The order of the checks is the
    // design, cheapest refusal first:
    //
    //   1. CONFIGURED    - is publishing to production switched on at all?
    //   2. AUTHORITY     - may this account publish anything?
    //   3. EXISTENCE     - is there such a board, and is its BETA state ahead of production?
    //   4. WHAT WAS SEEN - is BETA still exactly what the maintainer checked? (the content hash)
    //   5. PLAN          - what would be copied, and is anything refused?
    //   6. APPROVAL      - does this account's approval publish it? A plan that changes a shared
    //                      file needs a maintainer of the board AND the administrator (owner
    //                      decision, 2026-09-25): the first is recorded against this BETA state
    //                      and nothing is copied until the second arrives. See ApprovalRules.
    //   7. COPY, then record it.
    //
    // *** "CHECKED IN BETA" IS MADE CONCRETE BY STEP 4. *** A maintainer cannot be proved to have
    // looked, but they can be held to promoting exactly what they could have looked at: the
    // request names the BETA content hash the Maintainer tab showed them, and a publish that
    // has landed in BETA since changes that hash and refuses the promotion. The Maintainer tab
    // adds the human half - a box the maintainer ticks to say they checked it in CRT.
    //
    // Steps 3 to 7 run under PublishLock, so no publish can land in BETA between the check in
    // step 4 and the copy in step 7.
    //
    // *** FOR NOW, ONLY THE ADMINISTRATOR PUBLISHES (owner request, 2026-10-05). *** While
    // ServerOptions.ProductionPublishingAdministratorsOnly is on (its default), step 3 refuses a
    // maintainer with CRT.Data's StablePublishing sentence, the plan carries it as its refusal, and
    // the list never says a board awaits a maintainer - it says it waits for the administrator
    // (WaitsForAdministrator), and always awaits an administrator. A shared-file replacement needs
    // the administrator alone, and is still said to replace a shared file. Pushing back and
    // rejecting (BetaRollbackFlow) are untouched.
    // ###########################################################################################
    public sealed class ProductionPromotionFlow
    {
        private readonly ISubmissionStore thisStore;
        private readonly IAccountStore thisAccounts;
        private readonly PublishedBoardReader thisBoards;
        private readonly PublishLock thisLock;
        private readonly ILogger<ProductionPromotionFlow> thisLogger;

        // When a board was last found NOT to be in production already, per BETA and production
        // state (see RecordIfProductionAlreadyHoldsAsync) - so the list, read every minute by
        // every open Maintainer tab, does not rebuild the same plan each time.
        private readonly ConcurrentDictionary<string, DateTimeOffset> thisFoundDifferentUtc = new(StringComparer.Ordinal);

        // How long a "production differs" answer is trusted by the list before the trees are
        // compared again - a hand copy made meanwhile is noticed within this.
        internal static readonly TimeSpan DifferentRecheck = TimeSpan.FromMinutes(10);

        public ProductionPromotionFlow(
            ISubmissionStore store,
            IAccountStore accounts,
            PublishedBoardReader boards,
            PublishLock publishLock,
            ILogger<ProductionPromotionFlow> logger)
        {
            this.thisStore = store;
            this.thisAccounts = accounts;
            this.thisBoards = boards;
            this.thisLock = publishLock;
            this.thisLogger = logger;
        }

        public const string NotConfiguredMessage =
            "Publishing to the stable source is not switched on for this server. Until it is, BETA is copied to the stable source by hand.";

        // ###########################################################################################
        // The boards whose BETA state is ahead of production, that this account may promote -
        // leaving out only what the plan alone can reveal (a shared-file change), which the plan
        // step reports when the board is opened.
        // ###########################################################################################
        //
        // With `options` (the endpoint always passes them), a board whose record says it waits but
        // whose production copy already matches BETA - copied there by hand - is recorded as in
        // production and left out; see RecordIfProductionAlreadyHoldsAsync.
        // ###########################################################################################
        public async Task<IReadOnlyList<BoardRecord>> ListAwaitingAsync(
            ReviewAccess? access,
            ServerOptions? options = null,
            DateTimeOffset? nowUtc = null,
            CancellationToken cancellationToken = default)
        {
            if (!ReviewAuthority.CanReviewAnything(access))
                return [];

            IReadOnlyList<BoardRecord> boards = await this.thisStore.ListBoardsAsync(cancellationToken);

            var awaiting = new List<BoardRecord>();

            foreach (BoardRecord board in boards
                         .Where(ProductionPromotionRules.IsAwaitingProduction)
                         .Where(board => ReviewAuthority.CanPublish(access, board.BoardId)))
            {
                if (options is null)
                {
                    awaiting.Add(board);
                    continue;
                }

                if (await this.StillAwaitingFromListAsync(access, board, options, nowUtc ?? DateTimeOffset.UtcNow, cancellationToken) is { } current)
                    awaiting.Add(current);
            }

            return awaiting;
        }

        // ###########################################################################################
        // *** WHAT THE LIST RECORDS, IT RECORDS UNDER THE PUBLISH LOCK (code review, 2026-12-07). *** The list is a read every
        // open Maintainer tab makes each minute, and a board it finds already in stable is WRITTEN as in stable - which ran
        // with no lock, beside a promotion or a push-back in the middle of changing that very board, and recorded a hash
        // that no longer held, with a "found in stable" in the board's history for a board somebody had just published
        // there. So the lock is taken - only if free: a read waits for no publish, and a board passed over now is found
        // at the next minute's read - and the board is read again under it, so what is recorded is the board as it now
        // stands. The approval asks RecordIfProductionAlreadyHoldsAsync itself, holding the lock already (not re-entrant).
        //
        // The board as it now waits, or null when it waits no more - recorded as in stable here, or moved on meanwhile.
        // With the lock busy, the board as the list read it.
        // ###########################################################################################
        private async Task<BoardRecord?> StillAwaitingFromListAsync(
            ReviewAccess? access,
            BoardRecord board,
            ServerOptions options,
            DateTimeOffset nowUtc,
            CancellationToken cancellationToken)
        {
            if (!options.IsProductionPublishingConfigured)
                return board;

            using IDisposable? gate = this.thisLock.TryEnter();

            if (gate is null)
                return board;

            BoardRecord? current = await this.thisStore.FindBoardAsync(board.BoardId, cancellationToken);

            if (current is null || !ProductionPromotionRules.IsAwaitingProduction(current))
                return null;

            return await this.RecordIfProductionAlreadyHoldsAsync(access, current, options, nowUtc, useCache: true, cancellationToken)
                ? null
                : current;
        }

        // ###########################################################################################
        // THE "BETA > PROD" LIST AS THE MAINTAINER TAB READS IT: each waiting board with whether it
        // waits for THIS account and whether it carries a draft its contributor discarded.
        //
        // *** A FIXED NUMBER OF QUERIES, HOWEVER MANY BOARDS WAIT (code review, 2026-09-29). *** Every
        // open Maintainer tab reads this every minute, and it used to ask three queries per waiting
        // board - approvals, merged submissions and their discards - only to set two booleans. The
        // two facts are now asked for the whole list at once (GetProductionApprovalsForAsync,
        // GetBoardsCarryingDiscardedDraftsAsync), with the same bounds the panel and the mails use.
        //
        // The discard mark NEVER fails the list, as it never failed the plan: it is context.
        // ###########################################################################################
        public async Task<IReadOnlyList<ProductionListEntry>> ListEntriesAsync(
            ReviewAccess? access,
            ServerOptions options,
            DateTimeOffset nowUtc,
            CancellationToken cancellationToken = default)
        {
            IReadOnlyList<BoardRecord> boards = await this.ListAwaitingAsync(access, options, nowUtc, cancellationToken);

            if (boards.Count == 0 || access is null)
                return [];

            IReadOnlyDictionary<string, IReadOnlyList<GivenApproval>> approvals =
                await this.thisStore.GetProductionApprovalsForAsync(
                    boards
                        .Where(board => !string.IsNullOrWhiteSpace(board.ContentHash))
                        .Select(board => (board.BoardId, board.ContentHash!))
                        .ToList(),
                    cancellationToken);

            IReadOnlySet<string> discarded;

            try
            {
                discarded = await this.thisStore.GetBoardsCarryingDiscardedDraftsAsync(
                    boards.Select(board => (board.BoardId, board.ProductionPublishedUtc)).ToList(),
                    nowUtc,
                    cancellationToken);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                this.thisLogger.LogWarning(ex, "The Beta > Prod list could not read which boards carry a discarded draft.");
                discarded = new HashSet<string>(StringComparer.Ordinal);
            }

            bool administratorsOnly = options.ProductionPublishingAdministratorsOnly;

            return boards
                .Select(board =>
                {
                    // Every board listed is one this account may publish to BETA (ListAwaitingAsync);
                    // to stable, while only administrators publish there, only if it is one.
                    bool mayPublishToStable = ReviewAuthority.CanPublishToProduction(access, board.BoardId, administratorsOnly);

                    return new ProductionListEntry(
                        board.BoardId,
                        board.Manufacturer,
                        board.Hardware,
                        board.Board,
                        BetaRevision: board.CurrentRevision,
                        BetaContentHash: board.ContentHash,
                        board.ProductionRevision,
                        board.ProductionPublishedUtc,

                        // Whether it waits for THIS account or for the other approver - the BETA badge
                        // (2026-09-27). Never for a maintainer while only administrators publish to
                        // stable (2026-10-05): the badge would count work they cannot do.
                        AwaitsYou: mayPublishToStable &&
                            ProductionPromotionRules.AwaitsAccount(
                                approvals.TryGetValue(board.BoardId, out IReadOnlyList<GivenApproval>? given) ? given : [],
                                access.Account.Id,
                                administratorsOnly),

                        // A contributor whose work this carries discarded their own draft (2026-09-28) -
                        // marked on the list itself, so it is seen before the board is even opened.
                        CarriesDiscardedDraft: discarded.Contains(board.BoardId),

                        // ...and, for a maintainer shut out of the stable publish, WHY it is not
                        // theirs: it waits for the administrator, not for "the other approver".
                        WaitsForAdministrator: !mayPublishToStable);
                })
                .ToList();
        }

        // ###########################################################################################
        // *** A BOARD COPIED TO PRODUCTION BY HAND IS NOT WAITING FOR PRODUCTION (code review,
        // 2026-09-29). *** The record says a board waits while its BETA content hash differs from
        // the one its last PROMOTION recorded - and a board the project owner copied into production
        // by hand as root (as INSTALLING.md describes) was never promoted, so it stayed "waiting"
        // for ever: listed in Beta > Prod, and - through the one-in-BETA rule - blocking every new
        // approval of that board, with nothing telling the maintainer that a no-op "Publish to
        // production" would clear it.
        //
        // So the TREES are asked when the record says "waiting": production already holds this
        // BETA state when publishing it would copy nothing (every file the plan looks at is
        // unchanged, and there is at least one), remove nothing, and add no row to production's
        // drop-down lists. Then it is recorded as in production - the same record a promotion
        // writes, at `nowUtc` - and audited, so the board's history says how it got there.
        //
        // Never a false "yes" from a half-written BETA: a publish lands new files in BETA before its
        // record moves, and a file production lacks is a copy. A publish landing after the check
        // moves BETA's content hash past the one recorded here, so the board waits again.
        //
        // `useCache`: the list's minute check trusts a "differs" answer for DifferentRecheck, keyed
        // by both hashes, so it does not rebuild plans for boards genuinely waiting.
        // ###########################################################################################
        internal async Task<bool> RecordIfProductionAlreadyHoldsAsync(
            ReviewAccess? access,
            BoardRecord board,
            ServerOptions options,
            DateTimeOffset nowUtc,
            bool useCache,
            CancellationToken cancellationToken = default)
        {
            if (!options.IsProductionPublishingConfigured || !ProductionPromotionRules.IsAwaitingProduction(board))
                return false;

            string key = $"{board.BoardId}|{board.ContentHash}|{board.ProductionContentHash}";

            if (useCache &&
                this.thisFoundDifferentUtc.TryGetValue(key, out DateTimeOffset checkedUtc) &&
                nowUtc - checkedUtc < ProductionPromotionFlow.DifferentRecheck)
            {
                return false;
            }

            ProductionPromotionResult plan = await this.BuildPlanAsync(board, options, cancellationToken);

            bool holds = plan.CanPromote &&
                plan.Files.Count == 0 &&
                plan.UnchangedCount > 0 &&
                ProductionPromotionFlow.PreviewRemovals(options.DataTreeRoot!, options.ProductionDataTreeRoot!, board).Files.Count == 0 &&
                ProductionPromotionFlow.ListingForProduction(options.DataTreeRoot!, options.ProductionDataTreeRoot!, board.BoardId) is { IsReady: true, Insert: null };

            if (!holds)
            {
                this.thisFoundDifferentUtc[key] = nowUtc;
                return false;
            }

            this.thisFoundDifferentUtc.TryRemove(key, out _);

            await this.thisStore.SetBoardInProductionAsync(
                board.BoardId, board.CurrentRevision, board.ContentHash, nowUtc, cancellationToken);

            // ###########################################################################################
            // *** THE SERVER FOUND IT - NOBODY DID IT (code review, 2026-10-13). *** This runs from a
            // READ - whichever maintainer's CRT asked for the BETA > Stable list that minute - and the
            // row named that maintainer as the one who did it. It is audited with no actor now, and
            // the board's history names nobody for it (BoardHistoryRules).
            // ###########################################################################################
            await this.thisAccounts.WriteAuditAsync(
                new AuditEntry(
                    null,
                    BoardHistoryRules.ServerActorLabel,
                    BoardHistoryEvents.FoundInProduction,
                    board.BoardId,
                    $"revision {board.CurrentRevision}; the stable source already held every file ({plan.UnchangedCount})",
                    nowUtc),
                cancellationToken);

            this.thisLogger.LogInformation(
                "{BoardId} revision {Revision} was already in production (copied there outside CRT) - recorded as published to production.",
                board.BoardId, board.CurrentRevision);

            return true;
        }

        // ###########################################################################################
        // What promoting this board would copy - shown to the maintainer before they press the
        // button, from the same code that performs it.
        // ###########################################################################################
        public async Task<PromotionPlanOutcome> PlanAsync(
            ReviewAccess? access,
            string? boardId,
            ServerOptions options,
            CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(options);

            if (!options.IsProductionPublishingConfigured)
                return PromotionPlanOutcome.NotConfigured();

            if (!ReviewAuthority.CanReviewAnything(access))
                return PromotionPlanOutcome.Forbidden(ReviewAuthority.DescribeRefusal(access, null));

            BoardRecord? board = string.IsNullOrWhiteSpace(boardId)
                ? null
                : await this.thisStore.FindBoardAsync(boardId, cancellationToken);

            if (board is null)
                return PromotionPlanOutcome.NotFound("No such board.");

            if (!ReviewAuthority.CanPublish(access, board.BoardId))
                return PromotionPlanOutcome.Forbidden($"This account is not a maintainer of {board.BoardId}.");

            ProductionPromotionResult plan = await this.BuildPlanAsync(board, options, cancellationToken);
            ApprovalStatus approval = await this.ApprovalStatusAsync(
                access, board, plan, options.ProductionPublishingAdministratorsOnly, cancellationToken);

            // What the promotion would REMOVE from production, shown before anyone approves it.
            FileRemovalPreview removals = plan.CanPromote
                ? ProductionPromotionFlow.PreviewRemovals(options.DataTreeRoot!, options.ProductionDataTreeRoot!, board)
                : FileRemovalPreview.Nothing;

            // A board production does not list, and BETA does not list either, is refused here -
            // before anyone presses the button - rather than published to nobody.
            ListingForPublish listing = ProductionPromotionFlow.ListingForProduction(
                options.DataTreeRoot!, options.ProductionDataTreeRoot!, board.BoardId);

            string? refusal = ProductionPromotionFlow.RefusalFor(plan) ?? (listing.IsReady ? null : listing.Problem);

            // Only the administrator publishes to stable, for now (2026-10-05). The plan is still
            // shown in full - a maintainer may push the board back or reject it - but it carries
            // the reason, so the publish button is off. Said after the plan's own refusal, which a
            // maintainer can act on (placing the board, say).
            if (!ReviewAuthority.CanPublishToProduction(access, board.BoardId, options.ProductionPublishingAdministratorsOnly))
            {
                refusal = refusal is null
                    ? StablePublishing.AdministratorsOnlyMessage
                    : $"{refusal} {StablePublishing.AdministratorsOnlyMessage}";
            }

            return PromotionPlanOutcome.Planned(board, plan, refusal, approval) with { Removals = removals };
        }

        // ###########################################################################################
        // Promotes. See the class header for the order of the checks.
        // ###########################################################################################
        public Task<PromotionOutcome> PromoteAsync(
            ReviewAccess? access,
            string? boardId,
            string? expectedBetaContentHash,
            ServerOptions options,
            DateTimeOffset nowUtc,
            CancellationToken cancellationToken = default) =>
            this.PromoteAsync(access, boardId, expectedBetaContentHash, options, nowUtc, shownRemovals: null, cancellationToken);

        // `shownRemovals`: the files the maintainer was shown this would remove from production. The
        // publishing approval is refused when the list differs now - the same rule as a BETA
        // publish (ApprovePublishFlow step 5b).
        public async Task<PromotionOutcome> PromoteAsync(
            ReviewAccess? access,
            string? boardId,
            string? expectedBetaContentHash,
            ServerOptions options,
            DateTimeOffset nowUtc,
            IReadOnlyCollection<string>? shownRemovals,
            CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(options);

            // ---- 1 and 2 ----------------------------------------------------------------------
            if (!options.IsProductionPublishingConfigured)
                return PromotionOutcome.NotConfigured();

            if (!ReviewAuthority.CanReviewAnything(access))
                return PromotionOutcome.Forbidden(ReviewAuthority.DescribeRefusal(access, null));

            if (string.IsNullOrWhiteSpace(boardId))
                return PromotionOutcome.NotFound();

            using IDisposable gate = await this.thisLock.EnterAsync(cancellationToken);

            // ---- 3. The board, re-read under the lock ---------------------------------------
            BoardRecord? board = await this.thisStore.FindBoardAsync(boardId, cancellationToken);

            if (board is null)
                return PromotionOutcome.NotFound();

            if (!ReviewAuthority.CanPublish(access, board.BoardId))
                return PromotionOutcome.Forbidden($"This account is not a maintainer of {board.BoardId}.");

            // Only the administrator publishes to stable, for now (owner request, 2026-10-05) -
            // refused before anything is planned, and before an approval could be recorded.
            if (!ReviewAuthority.CanPublishToProduction(access, board.BoardId, options.ProductionPublishingAdministratorsOnly))
                return PromotionOutcome.Forbidden(StablePublishing.AdministratorsOnlyMessage);

            if (!ProductionPromotionRules.IsAwaitingProduction(board))
                return PromotionOutcome.Conflict("The stable source already has this board as it is in BETA. There is nothing to publish.");

            // ---- 4. What the maintainer checked ------------------------------------------------
            if (!string.Equals(board.ContentHash, expectedBetaContentHash?.Trim(), StringComparison.Ordinal))
            {
                return PromotionOutcome.Conflict(
                    "This board has changed in BETA since you opened it - another contribution has been published " +
                    "there. Check it again in CRT with the BETA data, then publish it to the stable source.");
            }

            // ---- 5. The plan -----------------------------------------------------------------
            ProductionPromotionResult plan = await this.BuildPlanAsync(board, options, cancellationToken);

            string? refusal = ProductionPromotionFlow.RefusalFor(plan);

            if (refusal is not null)
                return PromotionOutcome.Refused(refusal);

            // ---- 5b. Its row in production's drop-down lists (owner request, 2026-09-27) --------
            //
            // Decided before a file is copied, like every other refusal here.
            ListingForPublish listing = ProductionPromotionFlow.ListingForProduction(
                options.DataTreeRoot!, options.ProductionDataTreeRoot!, board.BoardId);

            if (!listing.IsReady)
                return PromotionOutcome.Refused(listing.Problem);

            // ---- 6. Is this the approval that publishes? --------------------------------------
            ApprovalStatus approval = await this.ApprovalStatusAsync(
                access, board, plan, options.ProductionPublishingAdministratorsOnly, cancellationToken);

            if (!approval.CanApprove)
                return PromotionOutcome.Conflict(ApprovePublishFlow.WhyNot(approval, "publishing this to the stable source"));

            if (!approval.ApprovalPublishes)
            {
                await this.thisStore.AddProductionApprovalAsync(
                    board.BoardId, board.ContentHash!, approval.YourRole!.Value,
                    access!.Account.Id, ApprovePublishFlow.Label(access), nowUtc, cancellationToken);

                IReadOnlyList<ApproverRole> stillWaiting = approval.WaitingFor
                    .Where(role => role != approval.YourRole)
                    .ToList();

                this.thisLogger.LogInformation(
                    "{Account} approved publishing {BoardId} to production as {Role}; waiting for {Waiting}.",
                    access.Account.Email, board.BoardId, approval.YourRole, string.Join(", ", stillWaiting));

                return PromotionOutcome.AwaitingApproval(board, stillWaiting);
            }

            // ---- 7. Copy, then record ---------------------------------------------------------
            // What this removes from production, and is it what the maintainer was shown?
            FileRemovalPreview removals = ProductionPromotionFlow.PreviewRemovals(
                options.DataTreeRoot!, options.ProductionDataTreeRoot!, board);

            // No list at all is an older maintainer application, not a changed list - see
            // ApprovePublishFlow.RemovalsNotSentMessage.
            if (!removals.Matches(shownRemovals))
            {
                return shownRemovals is null
                    ? PromotionOutcome.Refused(ApprovePublishFlow.RemovalsNotSentMessage)
                    : PromotionOutcome.Conflict(ProductionPromotionFlow.RemovalsChangedMessage);
            }

            PromotionCopyOutcome copy = await ProductionPromoter.CopyAsync(
                plan.Files,
                options.DataTreeRoot!,
                options.ProductionDataTreeRoot!,
                cancellationToken,
                logger: this.thisLogger);

            if (!copy.IsDone)
            {
                this.thisLogger.LogError(
                    "Publishing {BoardId} to production stopped after {Copied} file(s): {Error}",
                    board.BoardId, copy.FilesCopied, copy.Error);

                // Folders copied into production by hand: the administrator needs the command.
                if (copy.FoldersRefusing.Count > 0)
                {
                    this.thisLogger.LogError(
                        "Give the service its access to production's folders back with: {Command}",
                        TreeWriteAccess.FixCommand(copy.FoldersRefusing));
                }

                return PromotionOutcome.Refused(copy.Error ?? "The copy did not complete.");
            }

            // The stable source has been written: what follows records it, and a client giving up
            // must not leave it unrecorded (code review, 2026-10-13).
            cancellationToken = CancellationToken.None;

            // ---- 7b. The row in production's main Excel data file --------------------------------
            //
            // After the files, so it never names a board production does not have; before the
            // promotion is recorded, so a failure is retried by publishing again - the copy is
            // verified and the insert updates a row already there.
            if (listing.Insert is MasterRowInsert insert)
            {
                MasterListingEdit edit = MasterListing.Insert(insert.MasterPath, insert.Row, insert.AfterExcelDataFile, nowUtc);

                if (!edit.IsDone)
                {
                    this.thisLogger.LogError(
                        "Publishing {BoardId} to production: the files were copied but the row could not be added to [{Master}]: {Failure}",
                        board.BoardId, insert.MasterPath, edit.Failure);

                    return PromotionOutcome.Refused(
                        $"The files were copied, but the board could not be added to the stable source's drop-down lists: {edit.Failure} " +
                        "Publish it again once that is fixed.");
                }
            }

            // A system.json in production's copy of this board - retired, and possibly carried
            // across by hand from BETA before promotions existed. See RetiredBoardDescriptor.
            if (SubmissionPathRules.TryResolve(
                    options.ProductionDataTreeRoot!,
                    $"{board.Manufacturer}/{board.Hardware}/{board.Board}",
                    out string productionBoardFolder,
                    out _))
            {
                RetiredBoardDescriptor.TryRemove(options.ProductionDataTreeRoot!, productionBoardFolder, this.thisLogger);
            }

            // What the board no longer uses in production - only the files shown, and only those
            // still unused now the new workbooks are in place. Never fails the promotion.
            UnusedFileRemoval removal = UnusedFileRemover.Remove(options.ProductionDataTreeRoot!, removals.Files, this.thisLogger);

            // Said by the board's names - a stored file's place is its checksum. And only what nothing uses
            // any more (code review, 2026-11-02; ApprovePublishFlow's rule): a file replaced under its own
            // name leaves its earlier bytes to go under that name, and "1 unused file was removed" then
            // spoke of a file the board still lists - to the maintainer and in the board's History. The
            // board file is BETA's by now; one that cannot be read names everything, as before.
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? stillListed = PublishedBoardFiles.ByName(options.ProductionDataTreeRoot!, board.BoardId);
            IReadOnlyList<string> removedNames = removal.Removed
                .Select(removals.NameOf)
                .Where(name => stillListed?.ContainsKey(name.Trim()) != true)
                .ToList();

            // ###########################################################################################
            // *** FROM HERE ON NOTHING MAY UNDO THE ANSWER: THE STABLE TREE IS WRITTEN (code review, 2026-12-07). *** These
            // three database writes ran unguarded, so a hiccup threw out as a 500 for a board every user was about to download:
            // the endpoint's follow-up never ran - the stable checksum manifest not rewritten, nobody mailed - and the maintainer
            // read it as a failed publish. Each is contained and logged now, as the BETA publish's steps after its write are
            // (ApprovePublishFlow.AfterTheFactAsync). The board's record is tried once more: it is what says the board no longer
            // waits for stable (IsAwaitingProduction). Left behind for good, the list's next read finds stable holding BETA's
            // state and records it there (RecordIfProductionAlreadyHoldsAsync), so it heals by itself.
            // ###########################################################################################
            await this.AfterTheCopyAsync(board.BoardId, "the approval", attempts: 1, () => this.thisStore.AddProductionApprovalAsync(
                board.BoardId, board.ContentHash!, approval.YourRole!.Value,
                access!.Account.Id, ApprovePublishFlow.Label(access), nowUtc, cancellationToken));

            await this.AfterTheCopyAsync(board.BoardId, "the board as in the stable source", attempts: 2, () => this.thisStore.SetBoardInProductionAsync(
                board.BoardId, board.CurrentRevision, board.ContentHash, nowUtc, cancellationToken));

            await this.AfterTheCopyAsync(board.BoardId, "the audit row", attempts: 1, () => this.thisAccounts.WriteAuditAsync(
                new AuditEntry(
                    access!.Account.Id,
                    access.Account.Email,
                    ProductionPromotionFlow.PublishedAction,
                    board.BoardId,
                    $"revision {board.CurrentRevision}; {copy.FilesCopied} file(s) copied; {plan.UnchangedCount} unchanged; " +
                    $"{removedNames.Count} unused file(s) removed",
                    nowUtc),
                cancellationToken));

            this.thisLogger.LogInformation(
                "{Account} published {BoardId} revision {Revision} to production ({Copied} file(s) copied).",
                access!.Account.Email, board.BoardId, board.CurrentRevision, copy.FilesCopied);

            return PromotionOutcome.Published(board, copy.FilesCopied, board.ProductionPublishedUtc) with
            {
                RemovedFiles = removedNames
            };
        }

        // One database write after the stable tree is written: tried up to `attempts` times, a failure of the last logged at
        // Error rather than thrown - see step 7's end.
        private async Task AfterTheCopyAsync(string boardId, string what, int attempts, Func<Task> write)
        {
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    await write().ConfigureAwait(false);
                    return;
                }
                catch (Exception ex) when (attempt < attempts)
                {
                    this.thisLogger.LogWarning(ex, "Publishing {BoardId} to production: recording {What} failed; trying once more.", boardId, what);
                }
                catch (Exception ex)
                {
                    this.thisLogger.LogError(
                        ex,
                        "{BoardId} WAS published to production, but {What} could not be recorded in the database. The stable tree is correct.",
                        boardId,
                        what);

                    return;
                }
            }
        }

        public const string RemovalsChangedMessage =
            "The files this would remove from the stable source have changed since you opened it - another publish has " +
            "changed what uses them. Refresh, check the list, then publish.";

        // ###########################################################################################
        // THE FILES A PROMOTION WOULD REMOVE FROM PRODUCTION.
        //
        // After the promotion the board's file in production is BETA's, so the candidates are the
        // stored files production's board lists that BETA's does not (CRT 4.0 tree, 2026-10-25), and
        // production is then read with BETA's list standing in for its own. Bytes another production
        // board still lists are kept. A board file that cannot be read in either tree blocks the
        // removal rather than guessing. Each removal carries the name production's board knew it by.
        // ###########################################################################################
        internal static FileRemovalPreview PreviewRemovals(string betaRoot, string productionRoot, BoardRecord board)
        {
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? before = PublishedBoardFiles.ByName(productionRoot, board.BoardId);
            IReadOnlyDictionary<string, BoardDocument.StoredFileRow>? after = PublishedBoardFiles.ByName(betaRoot, board.BoardId);

            if (before is null || after is null)
            {
                string tree = before is null ? "the stable source's" : "BETA's";
                return new FileRemovalPreview([], $"Nothing is removed, because {tree} board file of [{board.BoardId}] could not be read.");
            }

            var names = new Dictionary<string, string>(StringComparer.Ordinal);

            foreach (BoardDocument.StoredFileRow file in before.Values)
            {
                if (PublishedBoardFiles.StoredRelative(file) is { Length: > 0 } stored)
                    names.TryAdd(stored, file.Name);
            }

            List<string> listedAfter = after.Values
                .Select(PublishedBoardFiles.StoredRelative)
                .Where(stored => stored.Length > 0)
                .ToList();

            // Only the board's own - see AutomaticRemovalScope.
            IReadOnlyList<string> candidates = AutomaticRemovalScope.Within(
                board.BoardId,
                DataTreeUsage.NoLongerCited(names.Keys, listedAfter));

            return FileRemovalPreview
                .Compute(
                    productionRoot,
                    candidates,
                    new Dictionary<string, IReadOnlyCollection<string>> { [DataTreeLayout.BoardFilePath(board.BoardId)] = listedAfter },
                    ApprovePublishFlow.PreviewReads)
                .Named(names);
        }

        public const string PublishedAction = "production.published";

        // ###########################################################################################
        // WHAT PRODUCTION'S DROP-DOWN LISTS NEED FROM THIS PROMOTION (owner decision, 2026-09-27:
        // "insert at the same place"): nothing when production lists the board already; its BETA
        // row, after the same neighbours, when only BETA does (MasterListing.TryResolvePlacement);
        // and a refusal when neither does - it has not been placed yet.
        //
        // Either file missing or unreadable changes nothing and refuses nothing: promotions worked
        // without these files before, and must not start failing on them.
        // ###########################################################################################
        internal static ListingForPublish ListingForProduction(string betaRoot, string productionRoot, string boardId)
        {
            string? betaMaster = MasterListing.NewestMasterPath(betaRoot);
            string? productionMaster = MasterListing.NewestMasterPath(productionRoot);

            if (betaMaster is null || productionMaster is null ||
                !MasterListing.TryRead(betaMaster, out IReadOnlyList<MasterListingRow> betaRows, out _) ||
                !MasterListing.TryRead(productionMaster, out IReadOnlyList<MasterListingRow> productionRows, out _))
            {
                return ListingForPublish.NothingToAdd;
            }

            if (MasterListing.IndexOfBoard(productionRows, boardId) >= 0)
                return ListingForPublish.NothingToAdd;

            int inBeta = MasterListing.IndexOfBoard(betaRows, boardId);

            if (inBeta < 0)
            {
                return ListingForPublish.Refused(
                    "This board is not in the drop-down lists in BETA or in the stable source, so nobody would see it. " +
                    "Place it in the Boards screen first.");
            }

            // Production can list another board under these names that BETA does not.
            if (MasterListing.NamesTakenBy(productionRows, boardId, betaRows[inBeta].HardwareName, betaRows[inBeta].BoardName) is MasterListingRow taken)
                return ListingForPublish.Refused(MasterListing.NamesTakenMessage(taken));

            MasterListing.TryResolvePlacement(betaRows, boardId, productionRows, out string? after);

            return ListingForPublish.Add(new MasterRowInsert(productionMaster, betaRows[inBeta], after));
        }

        // ###########################################################################################
        // Why this plan cannot be carried out at all, or null when it can.
        // ###########################################################################################
        private static string? RefusalFor(ProductionPromotionResult plan) =>
            plan.CanPromote ? null : string.Join(" ", plan.Problems.Select(problem => problem.Message));

        // ###########################################################################################
        // Where publishing this board to production stands for this account: the same rule as a
        // submission (ApprovalRules), with "changes a shared file" read off the PLAN and the
        // approvals given against the BETA content hash the plan was made from.
        //
        // `administratorsOnly` (2026-10-05): while only administrators publish to stable, a
        // shared-file change asks for no maintainer approval - nobody could give it, so the
        // administrator's would wait for ever - and the administrator's alone publishes: ApprovalRules'
        // "no maintainers" case. The shared-file fact itself is KEPT, so Required still names the
        // administrator and the screen still says the publish replaces a shared file (code review,
        // 2026-10-05: collapsing it to "any one approval" took that line off the administrator's
        // screen, before a publish that cannot be undone).
        // ###########################################################################################
        private async Task<ApprovalStatus> ApprovalStatusAsync(
            ReviewAccess? access,
            BoardRecord board,
            ProductionPromotionResult plan,
            bool administratorsOnly,
            CancellationToken cancellationToken)
        {
            bool hasMaintainers = plan.TouchesSharedFiles && !administratorsOnly &&
                (await this.thisAccounts.GetMaintainersOfBoardAsync(board.BoardId, cancellationToken))
                    .Any(ReviewAuthority.CanGiveMaintainerApproval);

            IReadOnlyList<GivenApproval> given = string.IsNullOrWhiteSpace(board.ContentHash)
                ? []
                : await this.thisStore.GetProductionApprovalsAsync(board.BoardId, board.ContentHash, cancellationToken);

            return ApprovalRules.Status(
                ApprovalRules.Required(plan.TouchesSharedFiles, hasMaintainers),
                given,
                ReviewAuthority.RoleIn(access, board.BoardId),
                access?.Account.Id);
        }

        // ###########################################################################################
        // The plan, from the two trees as they are now (CRT 4.0 tree, 2026-10-25): BETA's board file
        // and the files it lists, against what production holds - its board file's bytes, and which
        // of the stored files it has. A board file is compared by its bytes; a stored file by being
        // there, since its name is its checksum.
        // ###########################################################################################
        private Task<ProductionPromotionResult> BuildPlanAsync(
            BoardRecord board,
            ServerOptions options,
            CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();

            string betaRoot = options.DataTreeRoot ?? string.Empty;
            string productionRoot = options.ProductionDataTreeRoot ?? string.Empty;

            PublishedTreeView? production = PublishedTreeProbe.For(productionRoot, board.BoardId);

            if (!Directory.Exists(betaRoot) || production is null)
            {
                return Task.FromResult(new ProductionPromotionResult(
                    [],
                    0,
                    [new ValidationFinding
                    {
                        Severity = ValidationSeverity.Error,
                        Code = "promote.tree_unavailable",
                        Subject = board.BoardId,
                        Message = "The BETA or stable data tree could not be read on the server."
                    }],
                    TouchesSharedFiles: false));
            }

            string boardFile = DataTreeLayout.BoardFilePath(board.BoardId);
            PublishedBoardLocation inBeta = PublishedBoardLocator.LocateBoard(betaRoot, board.BoardId);
            BoardDocument? betaDocument = inBeta.Exists ? BoardFiles.ReadDocument(inBeta.WorkbookPath) : null;

            return Task.FromResult(ProductionPromotionPlan.Build(
                board.Manufacturer,
                board.Hardware,
                board.Board,
                betaDocument?.Files,
                betaDocument is null ? null : PublishedFileHashes.TryHash(betaRoot, boardFile),
                PublishedFileHashes.TryHash(productionRoot, boardFile),
                stored => PublishedBoardFiles.IsStored(betaRoot, stored),
                stored => PublishedBoardFiles.IsStored(productionRoot, stored),
                production.FindCaseVariant));
        }
    }

    public sealed record PromotionPlanOutcome(
        BoardRecord? Board,
        ProductionPromotionResult? Plan,
        string? Refusal,
        bool IsNotConfigured = false,
        bool IsForbidden = false,
        bool IsNotFound = false,
        ApprovalStatus? Approval = null)
    {
        public static PromotionPlanOutcome Planned(BoardRecord board, ProductionPromotionResult plan, string? refusal, ApprovalStatus approval) =>
            new(board, plan, refusal, Approval: approval);

        public static PromotionPlanOutcome NotConfigured() =>
            new(null, null, ProductionPromotionFlow.NotConfiguredMessage, IsNotConfigured: true);

        public static PromotionPlanOutcome Forbidden(string why) => new(null, null, why, IsForbidden: true);

        public static PromotionPlanOutcome NotFound(string why) => new(null, null, why, IsNotFound: true);

        // What promoting would remove from production - see ProductionPromotionFlow.PreviewRemovals.
        public FileRemovalPreview Removals { get; init; } = FileRemovalPreview.Nothing;
    }

    public sealed record PromotionOutcome(
        bool IsPublished,
        string Error,
        BoardRecord? Board = null,
        int FilesCopied = 0,
        DateTimeOffset? PreviousProductionPublishedUtc = null,
        bool IsNotConfigured = false,
        bool IsForbidden = false,
        bool IsNotFound = false,
        bool IsConflict = false)
    {
        public static PromotionOutcome Published(BoardRecord board, int filesCopied, DateTimeOffset? previous) =>
            new(true, string.Empty, board, filesCopied, previous);

        public static PromotionOutcome NotConfigured() =>
            new(false, ProductionPromotionFlow.NotConfiguredMessage, IsNotConfigured: true);

        public static PromotionOutcome Forbidden(string why) => new(false, why, IsForbidden: true);

        public static PromotionOutcome NotFound() => new(false, "No such board.", IsNotFound: true);

        public static PromotionOutcome Conflict(string why) => new(false, why, IsConflict: true);

        public static PromotionOutcome Refused(string why) => new(false, why);

        // The first of two approvals: recorded against this BETA state, nothing copied.
        public static PromotionOutcome AwaitingApproval(BoardRecord board, IReadOnlyList<ApproverRole> waitingFor) =>
            new(false, string.Empty, board) { WaitingFor = waitingFor };

        public IReadOnlyList<ApproverRole> WaitingFor { get; init; } = [];

        public bool IsAwaitingApproval => this.WaitingFor.Count > 0;

        // The files the promotion removed from production because nothing there used them any more.
        public IReadOnlyList<string> RemovedFiles { get; init; } = [];
    }
}
