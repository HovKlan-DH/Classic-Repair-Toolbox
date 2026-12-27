using System.Security.Cryptography;
using CRT.Server.Configuration;
using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Submissions;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;
using Microsoft.Extensions.Logging.Abstractions;
using Xunit;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // Covers publishing a board from BETA to PRODUCTION, end to end (owner request,
    // 2026-09-25): a real submission is published into a temp BETA tree through ApprovePublishFlow,
    // exactly as the Approve button does, and then promoted into a temp production tree.
    //
    // Asserted on the DISK, like ApprovePublishFlowTests: production is what every user downloads,
    // and the only honest way to test a refusal is to check nothing arrived there. The trees are
    // CRT 4.0 ones (2026-10-25): a board arrives as its board file and the stored bytes it lists.
    //
    // There are no shared files in that tree, so a promotion never needs a second approval; the
    // two-approval cases this class had for a shared-file replacement went with them (ApprovalRules
    // keeps its own tests).
    // ###########################################################################################
    [Collection("BoardFiles")]
    public sealed class ProductionPromotionFlowTests : IDisposable
    {
        private static readonly DateTimeOffset Now = new(2026, 9, 25, 12, 0, 0, TimeSpan.Zero);

        private const string BoardId = "Commodore/C64/250407";

        private readonly string thisRoot;
        private readonly string thisBeta;
        private readonly string thisProduction;
        private readonly string thisBlobRoot;

        public ProductionPromotionFlowTests()
        {
            this.thisRoot = Path.Combine(Path.GetTempPath(), "crt-promote", Guid.NewGuid().ToString("N"));
            this.thisBeta = Path.Combine(this.thisRoot, "app-data-BETA", "Data");
            this.thisProduction = Path.Combine(this.thisRoot, "app-data", "Data");
            this.thisBlobRoot = Path.Combine(this.thisRoot, "blobs");

            Directory.CreateDirectory(this.thisBeta);
            Directory.CreateDirectory(this.thisProduction);
            Directory.CreateDirectory(this.thisBlobRoot);

            // The generation the BETA publish writes into - see ApprovePublishFlowTests. A real
            // workbook: the fixture's board is new, and its publish adds its row (2026-09-27).
            DataTreeBuilder.ListingMaster(this.thisBeta, ApprovePublishFlowTests.OtherListedBoard);
        }

        public void Dispose()
        {
            try
            {
                Directory.Delete(this.thisRoot, recursive: true);
            }
            catch (IOException)
            {
                // A leftover temp folder is harmless.
            }
        }

        // `administratorsOnly` is OFF here unless a test asks for it, although the server defaults
        // it ON: the tests below describe a maintainer publishing their own boards, as designed
        // (2026-09-25). The "for now, only the administrator" rule (2026-10-05) has its own tests at
        // the end of the class.
        private ServerOptions Options(bool configured = true, bool administratorsOnly = false) => new()
        {
            DataTreeRoot = this.thisBeta,
            ProductionTreeRoot = Path.Combine(this.thisRoot, "app-data"),
            ProductionDataTreeRoot = configured ? this.thisProduction : null,
            ProductionManifestPath = configured ? Path.Combine(this.thisRoot, "app-data", "dataChecksums.json") : null,
            ProductionPublicDataBaseUrl = configured ? "https://example.com/app-data/Data" : null,
            ProductionPublishingAdministratorsOnly = administratorsOnly
        };

        private static ReviewAccess Admin() =>
            ReviewAccess.For(ProductionPromotionFlowTests.Account(1, administrator: true));

        private static ReviewAccess MaintainerOf(params string[] boards) =>
            ReviewAccess.For(ProductionPromotionFlowTests.Account(2, administrator: false), boards);

        private static AccountRecord Account(long id, bool administrator) =>
            new(id, $"a{id}@example.com", $"a{id}@example.com", "hash", $"A{id}",
                IsVerified: true, IsAdministrator: administrator, IsLocked: false,
                ProductionPromotionFlowTests.Now, null);

        private BlobStore Blobs() => new(this.thisBlobRoot, NullLogger<BlobStore>.Instance);

        private static byte[] Png(string marker) => PublishExecutorTests.Png(marker);

        private async Task<string> PutBlobAsync(byte[] bytes)
        {
            string hash = Convert.ToHexStringLower(SHA256.HashData(bytes));

            BlobStore blobs = this.Blobs();
            using var content = new MemoryStream(bytes);
            await blobs.AppendChunkAsync(99, hash, 0, content, bytes.Length, CancellationToken.None);
            await blobs.TryCompleteAsync(99, hash, bytes.Length, CancellationToken.None);

            return hash;
        }

        // ###########################################################################################
        // Publishes a one-image submission into BETA, the way the Approve button does, and returns
        // the store holding the board's row with its new BETA content hash.
        // ###########################################################################################
        private async Task<FakeSubmissionStore> PublishToBetaAsync(
            FakeSubmissionStore? store = null,
            string image = ProductionPromotionFlowTests.SheetName,
            string marker = "SHEET1",
            DateTimeOffset? when = null)
        {
            store ??= new FakeSubmissionStore();

            long id = await this.PendingAsync(store, image, marker);

            var approvals = new ApprovePublishFlow(
                new PublishExecutor(this.Blobs(), store, NullLogger<PublishExecutor>.Instance),
                new PublishedBoardReader(NullLogger<PublishedBoardReader>.Instance),
                store,
                new FakeAccountStore(),
                NullLogger<ApprovePublishFlow>.Instance);

            ApproveOutcome outcome = await approvals.ApproveAsync(
                id, ProductionPromotionFlowTests.Admin(), this.thisBeta, when ?? ProductionPromotionFlowTests.Now, CancellationToken.None);

            Assert.True(outcome.IsPublished, outcome.Error);

            return store;
        }

        // A pending one-image submission of the fixture's board, placed in the drop-down lists.
        private async Task<long> PendingAsync(
            FakeSubmissionStore store,
            string image = ProductionPromotionFlowTests.SheetName,
            string marker = "SHEET1")
        {
            byte[] bytes = ProductionPromotionFlowTests.Png(marker);
            string hash = await this.PutBlobAsync(bytes);

            var manifest = new SubmissionManifest
            {
                BoardId = ProductionPromotionFlowTests.BoardId,
                Manufacturer = "Commodore",
                Hardware = "C64",
                Board = "250407",
                Files = [new SubmissionFile { Path = image, Sha256 = hash, SizeBytes = bytes.LongLength }]
            };

            manifest.Rows.BoardLocalFiles.Add(new BoardLocalFileEntry { File = image });
            manifest.Rows.RevisionDate = "2026-September-25";
            manifest.Rows.Components.Add(new ComponentEntry { Category = "IC", BoardLabel = "U8", FriendlyName = "PLA" });

            long id = await store.CreateAsync(
                new NewSubmission(
                    manifest.BoardId, manifest.Manufacturer, manifest.Hardware, manifest.Board,
                    null, "contributor@example.com", "192.0.2.1", "hash", "r0", "A change.", 1,
                    [.. manifest.Files], ProductionPromotionFlowTests.Now, ProductionPromotionFlowTests.Now.AddHours(24)),
                CancellationToken.None);

            await store.SavePayloadAsync(id, manifest, CancellationToken.None);
            await store.SetStateAsync(id, SubmissionState.Pending, ProductionPromotionFlowTests.Now, CancellationToken.None);

            // A new board is placed in the drop-down lists before it can reach BETA (2026-09-27).
            await store.SetPlacementAsync(manifest.BoardId, ApprovePublishFlowTests.Placement(), 1, ProductionPromotionFlowTests.Now, CancellationToken.None);

            return id;
        }

        // What the project owner does by hand as root: the whole BETA data tree copied into production.
        private void CopyBetaToProductionByHand()
        {
            foreach (string file in Directory.EnumerateFiles(this.thisBeta, "*", SearchOption.AllDirectories))
            {
                string target = Path.Combine(this.thisProduction, Path.GetRelativePath(this.thisBeta, file));
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                File.Copy(file, target, overwrite: true);
            }
        }

        private ProductionPromotionFlow Flow(FakeSubmissionStore store, FakeAccountStore? accounts = null, PublishLock? publishLock = null) =>
            new(
                store,
                accounts ?? new FakeAccountStore(),
                new PublishedBoardReader(NullLogger<PublishedBoardReader>.Instance),
                publishLock ?? new PublishLock(),
                NullLogger<ProductionPromotionFlow>.Instance);

        private static string BetaHashOf(FakeSubmissionStore store) =>
            store.PublishedBoards[ProductionPromotionFlowTests.BoardId].ContentHash;

        private string InProduction(string relative) =>
            Path.Combine(this.thisProduction, relative.Replace('/', Path.DirectorySeparatorChar));

        // The board's file, and where the bytes of the image a submission carries are stored.
        private const string BoardFile = "Commodore/C64/250407/board.json";
        private const string SheetName = "Images/sheet1.png";

        private static string StoredOf(string marker, string name) =>
            DataTreeLayout.StoredFilePath(DataTreeBuilder.Sha(ProductionPromotionFlowTests.Png(marker)), name);

        private static readonly string Sheet = ProductionPromotionFlowTests.StoredOf("SHEET1", ProductionPromotionFlowTests.SheetName);

        // -----------------------------------------------------------------------------------
        // The happy path
        // -----------------------------------------------------------------------------------

        [Fact]
        public async Task A_maintainer_of_the_board_publishes_it_to_production_and_the_board_arrives_whole()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);

            // The board file and the image's stored bytes - the whole board. No system.json: retired.
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.Sheet)));
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
            Assert.False(File.Exists(this.InProduction("Commodore/C64/250407/system.json")));

            // And the board READS BACK from production through the ordinary reader.
            BoardData? board = await BoardDataReader.LoadAsync(
                this.InProduction(ProductionPromotionFlowTests.BoardFile), "promote-" + Guid.NewGuid().ToString("N"));

            Assert.Equal("U8", Assert.Single(board!.Components).BoardLabel);
            Assert.Equal(
                ProductionPromotionFlowTests.SheetName,
                Assert.Single(BoardFiles.ReadDocument(this.InProduction(ProductionPromotionFlowTests.BoardFile))!.Files).Name);

            // Recorded, so it is no longer waiting.
            Assert.Equal(ProductionPromotionFlowTests.BetaHashOf(store), store.ProductionBoards[ProductionPromotionFlowTests.BoardId].ContentHash);
            Assert.False(ProductionPromotionRules.IsAwaitingProduction(await store.FindBoardAsync(ProductionPromotionFlowTests.BoardId)));
        }

        [Fact]
        public async Task A_board_json_already_in_production_is_REMOVED_by_the_promotion()
        {
            // Retired (2026-09-25): one carried across by hand before promotions existed must not
            // stay where every user downloads it.
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            string leftover = this.InProduction("Commodore/C64/250407/system.json");
            Directory.CreateDirectory(Path.GetDirectoryName(leftover)!);
            await File.WriteAllTextAsync(leftover, "{}");

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.False(File.Exists(leftover));
        }

        [Fact]
        public async Task A_promotion_is_written_to_the_audit_trail()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();

            await this.Flow(store, accounts).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            AuditEntry entry = Assert.Single(accounts.Audit);
            Assert.Equal(ProductionPromotionFlow.PublishedAction, entry.Action);
            Assert.Equal(ProductionPromotionFlowTests.BoardId, entry.Subject);
        }

        // ###########################################################################################
        // *** A FAILURE AFTER THE STABLE TREE IS WRITTEN IS STILL A PUBLISH (code review, 2026-12-07). *** Recording the
        // approval, the board's place in stable and the audit row ran unguarded after the copy, so a database hiccup threw
        // out as a 500: the stable manifest was never rewritten and nobody was mailed for a board every user was about to
        // download. Each is contained now - the board's record tried once more, as it says what waits for stable.
        // ###########################################################################################
        [Fact]
        public async Task A_database_failure_after_the_stable_copy_still_answers_published()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore { FailAuditWrites = true };
            int tries = 0;
            store.FailAddProductionApproval = true;
            store.BeforeBoardInProduction = () =>
            {
                if (++tries == 1)
                    throw new InvalidOperationException("The database is not reachable.");
            };

            PromotionOutcome outcome = await this.Flow(store, accounts).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
            Assert.Equal(2, tries);
            Assert.Equal(ProductionPromotionFlowTests.BetaHashOf(store), store.ProductionBoards[ProductionPromotionFlowTests.BoardId].ContentHash);
        }

        // Its record failing for good: still a publish, and the list finds the board in stable at its next read.
        [Fact]
        public async Task A_promotion_whose_record_fails_for_good_is_still_published_and_the_list_finds_it_in_stable()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            bool databaseDown = true;
            store.BeforeBoardInProduction = () =>
            {
                if (databaseDown)
                    throw new InvalidOperationException("The database is not reachable.");
            };

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.False(store.ProductionBoards.ContainsKey(ProductionPromotionFlowTests.BoardId));

            databaseDown = false;

            IReadOnlyList<BoardRecord> waiting = await this.Flow(store).ListAwaitingAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.Empty(waiting);
            Assert.Equal(ProductionPromotionFlowTests.BetaHashOf(store), store.ProductionBoards[ProductionPromotionFlowTests.BoardId].ContentHash);
        }

        [Fact]
        public async Task A_second_promotion_copies_ONLY_what_changed_in_BETA_since()
        {
            // The ordinary life of a board: a typo fix in BETA must not rewrite every image in
            // production.
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            // A second submission to the same board adds one image.
            await this.PublishToBetaAsync(store, "Images/sheet2.png", "SHEET2", ProductionPromotionFlowTests.Now.AddHours(1));

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Null(plan.Refusal);
            Assert.Contains(plan.Plan!.Files, file =>
                file.Path == ProductionPromotionFlowTests.StoredOf("SHEET2", "Images/sheet2.png") &&
                file.Name == "Images/sheet2.png" &&
                file.Change == PromotionChange.Added);
            Assert.DoesNotContain(plan.Plan.Files, file => file.Name == ProductionPromotionFlowTests.SheetName);
        }

        // ###########################################################################################
        // *** BYTES STABLE ALREADY STORES ARE NOT COPIED AGAIN (CRT 4.0 tree, 2026-10-25). *** A
        // file's bytes are stored once for every board naming them: the image another stable board
        // already lists is there, so only the board file arrives - and the board still reads whole.
        // ###########################################################################################
        [Fact]
        public async Task Bytes_the_stable_source_already_stores_are_not_copied_again()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            DataTreeBuilder.BoardWithBytes(this.thisProduction, "Commodore/C128/310378", ("the same sheet.png", ProductionPromotionFlowTests.Png("SHEET1")));
            DateTime before = File.GetLastWriteTimeUtc(this.InProduction(ProductionPromotionFlowTests.Sheet));

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Equal([ProductionPromotionFlowTests.BoardFile], plan.Plan!.Files.Select(file => file.Path));

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
            Assert.Equal(before, File.GetLastWriteTimeUtc(this.InProduction(ProductionPromotionFlowTests.Sheet)));
        }

        // -----------------------------------------------------------------------------------
        // "Only after he has checked it in BETA"
        // -----------------------------------------------------------------------------------

        [Fact]
        public async Task If_BETA_changed_since_the_maintainer_looked_NOTHING_is_copied()
        {
            // *** THE CHECKED-IN-BETA INTERLOCK. *** The maintainer checked one state; another
            // contribution was published into BETA after that. Promoting now would send out work
            // nobody looked at.
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            string checkedHash = ProductionPromotionFlowTests.BetaHashOf(store);

            await this.PublishToBetaAsync(store, "Images/sheet2.png", "SHEET2", ProductionPromotionFlowTests.Now.AddHours(1));

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, checkedHash,
                this.Options(), ProductionPromotionFlowTests.Now);

            Assert.False(outcome.IsPublished);
            Assert.True(outcome.IsConflict);
            Assert.Contains("changed in BETA", outcome.Error, StringComparison.Ordinal);
            Assert.False(Directory.Exists(this.InProduction("Commodore")));
            Assert.False(Directory.Exists(this.InProduction(DataTreeLayout.FilesFolder)));
        }

        [Fact]
        public async Task A_board_production_already_has_is_a_conflict_not_a_second_copy()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            string hash = ProductionPromotionFlowTests.BetaHashOf(store);

            await this.Flow(store).PromoteAsync(ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, hash, this.Options(), ProductionPromotionFlowTests.Now);

            PromotionOutcome again = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, hash, this.Options(), ProductionPromotionFlowTests.Now.AddMinutes(1));

            Assert.True(again.IsConflict);
        }

        // -----------------------------------------------------------------------------------
        // Who may
        // -----------------------------------------------------------------------------------

        [Fact]
        public async Task A_maintainer_of_ANOTHER_board_cannot_publish_it_to_production_and_nothing_arrives()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.MaintainerOf("Commodore/C128/310378"),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsForbidden);
            Assert.False(Directory.Exists(this.InProduction("Commodore")));
        }

        // An account store in which the board HAS a maintainer (account 2, MaintainerOf's id).
        private static FakeAccountStore AccountsWithAMaintainer()
        {
            // The pool row AND its account: the store drops a row whose account is missing, as
            // the real join does.
            var accounts = new FakeAccountStore();
            accounts.Accounts[2] = ProductionPromotionFlowTests.Account(2, administrator: false);
            accounts.Maintainers.Add((ProductionPromotionFlowTests.BoardId, 2));
            return accounts;
        }

        // ###########################################################################################
        // *** ONE APPROVAL PUBLISHES (CRT 4.0 tree, 2026-10-25). *** A shared file replaced was the
        // one case that needed the board's maintainer AND the administrator (owner decision,
        // 2026-09-25); in the 4.0 tree no file is shared - bytes another board also lists are stored
        // once and never change - so the maintainer alone publishes, even beside such bytes.
        // ###########################################################################################
        [Fact]
        public async Task A_promotion_is_published_by_the_maintainer_alone_even_beside_bytes_another_board_lists()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            DataTreeBuilder.BoardWithBytes(this.thisProduction, "Commodore/C128/310378", ("the same sheet.png", ProductionPromotionFlowTests.Png("SHEET1")));
            FakeAccountStore accounts = ProductionPromotionFlowTests.AccountsWithAMaintainer();

            PromotionPlanOutcome plan = await this.Flow(store, accounts).PlanAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.False(plan.Plan!.TouchesSharedFiles);
            Assert.True(plan.Approval!.ApprovalPublishes);

            PromotionOutcome outcome = await this.Flow(store, accounts).PromoteAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
        }

        // ###########################################################################################
        // *** A BOARD COPIED TO PRODUCTION BY HAND IS NOT WAITING FOR PRODUCTION (code review,
        // 2026-09-29). *** Its record said it waited for ever - it was never PROMOTED - so it sat in
        // Beta > Prod and blocked every new approval of the board. The list now asks the trees:
        // production already holding exactly BETA's state is recorded as in production, audited,
        // and left out.
        // ###########################################################################################
        [Fact]
        public async Task A_board_copied_to_production_by_hand_is_not_waiting_and_is_recorded_as_in_production()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();

            this.CopyBetaToProductionByHand();

            IReadOnlyList<BoardRecord> waiting = await this.Flow(store, accounts).ListAwaitingAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now.AddHours(1));

            Assert.Empty(waiting);
            Assert.Equal(ProductionPromotionFlowTests.BetaHashOf(store), store.ProductionBoards[ProductionPromotionFlowTests.BoardId].ContentHash);
            Assert.Contains(accounts.Audit, entry =>
                entry.Action == BoardHistoryEvents.FoundInProduction && entry.Subject == ProductionPromotionFlowTests.BoardId);

            // *** BY THE SERVER, NOT BY WHOEVER'S CRT ASKED (code review, 2026-10-13). *** It is found
            // while somebody's CRT reads the list - a GET - and the row named that account as its doer.
            AuditEntry found = accounts.Audit.Single(entry => entry.Action == BoardHistoryEvents.FoundInProduction);
            Assert.Null(found.ActorAccountId);
            Assert.Equal(BoardHistoryRules.ServerActorLabel, found.ActorLabel);
            Assert.DoesNotContain("production", found.Detail, StringComparison.Ordinal);
        }

        // The other half, which matters as much: a board production genuinely lacks keeps waiting,
        // and nothing is recorded for it.
        [Fact]
        public async Task A_board_production_does_not_have_keeps_waiting_and_nothing_is_recorded()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();

            IReadOnlyList<BoardRecord> waiting = await this.Flow(store, accounts).ListAwaitingAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now.AddHours(1));

            Assert.Single(waiting);
            Assert.False(store.ProductionBoards.ContainsKey(ProductionPromotionFlowTests.BoardId));
            Assert.DoesNotContain(accounts.Audit, entry => entry.Action == BoardHistoryEvents.FoundInProduction);
        }

        // ###########################################################################################
        // *** THE LIST WRITES WHAT IT FINDS ONLY UNDER THE PUBLISH LOCK (code review, 2026-12-07). *** Every open Maintainer
        // tab reads the list each minute, and a board found in stable is RECORDED there - a write, which ran beside a
        // promotion or a push-back in the middle of changing the same board, and recorded a hash that was no longer so.
        // A publish holding the lock: the list records nothing this time, the board stays listed, and the next read finds it.
        // ###########################################################################################
        [Fact]
        public async Task While_a_publish_holds_the_lock_the_list_records_nothing_and_its_next_read_finds_the_board()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();
            var publishLock = new PublishLock();
            ProductionPromotionFlow flow = this.Flow(store, accounts, publishLock);

            this.CopyBetaToProductionByHand();

            using (await publishLock.EnterAsync())
            {
                IReadOnlyList<BoardRecord> duringPublish = await flow.ListAwaitingAsync(
                    ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now.AddHours(1));

                Assert.Single(duringPublish);
                Assert.False(store.ProductionBoards.ContainsKey(ProductionPromotionFlowTests.BoardId));
                Assert.DoesNotContain(accounts.Audit, entry => entry.Action == BoardHistoryEvents.FoundInProduction);
            }

            IReadOnlyList<BoardRecord> after = await flow.ListAwaitingAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now.AddHours(1));

            Assert.Empty(after);
            Assert.Contains(accounts.Audit, entry => entry.Action == BoardHistoryEvents.FoundInProduction);
        }

        // And the board is read again under the lock: a promotion finished after the list's read leaves nothing to find -
        // no "found in stable" in the board's history for a board somebody just published there.
        [Fact]
        public async Task A_promotion_landing_after_the_lists_read_is_not_found_in_stable_again()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();
            var publishLock = new PublishLock();
            ProductionPromotionFlow flow = this.Flow(store, accounts, publishLock);

            store.AfterListBoards = async () =>
            {
                store.AfterListBoards = null;

                PromotionOutcome promoted = await flow.PromoteAsync(
                    ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                    ProductionPromotionFlowTests.BetaHashOf(store), this.Options(), ProductionPromotionFlowTests.Now);

                Assert.True(promoted.IsPublished, promoted.Error);
            };

            IReadOnlyList<BoardRecord> waiting = await flow.ListAwaitingAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now.AddHours(1));

            Assert.Empty(waiting);
            Assert.DoesNotContain(accounts.Audit, entry => entry.Action == BoardHistoryEvents.FoundInProduction);
        }

        // ###########################################################################################
        // The same check behind the one-in-BETA rule: a second submission of a board whose BETA
        // state was copied to production by hand is approved, where it was refused for ever.
        // ###########################################################################################
        [Fact]
        public async Task A_second_approval_goes_through_once_production_holds_BETA_by_hand()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            var accounts = new FakeAccountStore();

            var approvals = new ApprovePublishFlow(
                new PublishExecutor(this.Blobs(), store, NullLogger<PublishExecutor>.Instance),
                new PublishedBoardReader(NullLogger<PublishedBoardReader>.Instance),
                store,
                accounts,
                NullLogger<ApprovePublishFlow>.Instance,
                publishLock: null,
                options: this.Options(),
                production: this.Flow(store, accounts));

            long second = await this.PendingAsync(store, "Images/sheet2.png", "SHEET2");

            // Still genuinely waiting: refused, as the rule says.
            ApproveOutcome refused = await approvals.ApproveAsync(
                second, ProductionPromotionFlowTests.Admin(), this.thisBeta, ProductionPromotionFlowTests.Now.AddMinutes(1), CancellationToken.None);

            Assert.False(refused.IsPublished);
            Assert.Equal(OneSubmissionInBeta.BusyMessage(ProductionPromotionFlowTests.BoardId), refused.Error);

            // Copied to production by hand: the same approval goes through.
            this.CopyBetaToProductionByHand();

            ApproveOutcome published = await approvals.ApproveAsync(
                second, ProductionPromotionFlowTests.Admin(), this.thisBeta, ProductionPromotionFlowTests.Now.AddMinutes(2), CancellationToken.None);

            Assert.True(published.IsPublished, published.Error);
        }

        // ###########################################################################################
        // *** THE LIST ASKS A FIXED NUMBER OF QUERIES, HOWEVER MANY BOARDS WAIT (code review,
        // 2026-09-29). *** Every open Maintainer tab reads it every minute, and it used to ask three
        // queries per waiting board to set two booleans. Four boards here: one this account has
        // already approved for production, one carrying a submission whose contributor discarded
        // their draft - both flags still right, from one approvals read and one discards read.
        // ###########################################################################################
        [Fact]
        public async Task The_list_reads_its_two_facts_once_for_every_waiting_board_together()
        {
            var store = new FakeSubmissionStore();
            string[] ids = ["Commodore/C64/250407", "Commodore/C64/250425", "Commodore/C128/310378", "Commodore/VIC20/250403"];

            foreach (string id in ids)
            {
                string[] parts = id.Split('/');
                await store.EnsureBoardAsync(id, parts[0], parts[1], parts[2], "pipeline", ProductionPromotionFlowTests.Now);
                store.PublishedBoards[id] = new PublishedBoardRow("2026-September-25", "beta-" + parts[2], ProductionPromotionFlowTests.Now);
            }

            // The administrator (account 1) has approved the second one's BETA state for production.
            store.ProductionApprovals[(ids[1], "beta-250425")] =
                [new GivenApproval(ApproverRole.Administrator, "A1", ProductionPromotionFlowTests.Now, 1)];

            // A merged submission of the third, whose contributor has since discarded their draft.
            long merged = await store.CreateAsync(
                new NewSubmission(
                    ids[2], "Commodore", "C128", "310378", null, "c@example.com", "192.0.2.1", "hash", "r0",
                    "A fix.", 1, [], ProductionPromotionFlowTests.Now.AddDays(-2), ProductionPromotionFlowTests.Now.AddDays(-1)),
                CancellationToken.None);
            await store.SetStateAsync(merged, SubmissionState.Merged, ProductionPromotionFlowTests.Now.AddDays(-1), CancellationToken.None);
            await store.RecordDraftDiscardedAsync(merged, ProductionPromotionFlowTests.Now.AddHours(-1), CancellationToken.None);

            IReadOnlyList<ProductionListEntry> entries = await this.Flow(store).ListEntriesAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(), ProductionPromotionFlowTests.Now);

            Assert.Equal(4, entries.Count);
            Assert.False(entries.Single(entry => entry.BoardId == ids[1]).AwaitsYou);
            Assert.True(entries.Single(entry => entry.BoardId == ids[0]).AwaitsYou);
            Assert.True(entries.Single(entry => entry.BoardId == ids[2]).CarriesDiscardedDraft);
            Assert.False(entries.Single(entry => entry.BoardId == ids[3]).CarriesDiscardedDraft);

            // One read of each fact for the whole list - never one per board.
            Assert.Equal(1, store.ProductionApprovalReads);
            Assert.Equal(1, store.DraftDiscardReads);
            Assert.Equal(0, store.MergedSubmissionReads);
        }

        [Fact]
        public async Task The_list_offers_a_maintainer_only_their_own_boards()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            Assert.Single(await this.Flow(store).ListAwaitingAsync(ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId)));
            Assert.Empty(await this.Flow(store).ListAwaitingAsync(ProductionPromotionFlowTests.MaintainerOf("Commodore/C128/310378")));
            Assert.Single(await this.Flow(store).ListAwaitingAsync(ProductionPromotionFlowTests.Admin()));
        }

        // -----------------------------------------------------------------------------------
        // Switched off
        // -----------------------------------------------------------------------------------

        [Fact]
        public async Task With_the_production_settings_unset_nothing_can_be_promoted()
        {
            // A server configured before this existed must be exactly as unable to write
            // production as it always was.
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store), this.Options(configured: false), ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsNotConfigured);
            Assert.False(Directory.Exists(this.InProduction("Commodore")));

            Assert.True((await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options(configured: false))).IsNotConfigured);
        }

        // ###########################################################################################
        // WHAT A PROMOTION REMOVES FROM PRODUCTION (owner decisions, 2026-09-25: no orphan
        // files, and the list shown BEFORE anyone approves). Production holds the older board,
        // which lists a manual the BETA board no longer does - the sheet the same bytes as BETA's.
        // In the CRT 4.0 tree what goes is the manual's STORED file; the maintainer is shown it by
        // the name the board knew it by (FileRemovalPreview.Names).
        // ###########################################################################################
        private const string OldManualName = "old-manual.pdf";
        private const string OldManualContent = "the old manual";

        private static readonly string OldManual = DataTreeBuilder.Stored(ProductionPromotionFlowTests.OldManualContent, ProductionPromotionFlowTests.OldManualName);

        private void ProductionHasTheOlderBoard(params (string Name, byte[] Bytes)[] more)
        {
            DataTreeBuilder.Master(this.thisProduction, ProductionPromotionFlowTests.BoardId);
            DataTreeBuilder.BoardWithBytes(
                this.thisProduction,
                ProductionPromotionFlowTests.BoardId,
                [
                    (ProductionPromotionFlowTests.SheetName, ProductionPromotionFlowTests.Png("SHEET1")),
                    (ProductionPromotionFlowTests.OldManualName, System.Text.Encoding.UTF8.GetBytes(ProductionPromotionFlowTests.OldManualContent)),
                    .. more
                ]);
        }

        [Fact]
        public async Task The_plan_shows_what_publishing_to_production_would_remove()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard();

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.False(plan.Removals.IsBlocked, plan.Removals.BlockedBecause);
            Assert.Equal([ProductionPromotionFlowTests.OldManual], plan.Removals.Files);
            Assert.Equal(ProductionPromotionFlowTests.OldManualName, plan.Removals.NameOf(ProductionPromotionFlowTests.OldManual));
        }

        // ###########################################################################################
        // *** BYTES ANOTHER STABLE BOARD LISTS STAY (CRT 4.0 tree, 2026-10-25). *** The older board
        // also listed a datasheet another stable board lists too - stored once for both. It is not
        // on the list the maintainer is shown, and stays.
        // ###########################################################################################
        [Fact]
        public async Task Bytes_another_stable_board_lists_are_not_removed_from_production()
        {
            byte[] datasheet = System.Text.Encoding.UTF8.GetBytes("the 6526 datasheet");
            string stored = DataTreeLayout.StoredFilePath(DataTreeBuilder.Sha(datasheet), "6526.pdf");

            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard(("6526.pdf", datasheet));
            DataTreeBuilder.Master(this.thisProduction, ProductionPromotionFlowTests.BoardId, "Commodore/C128/310378");
            DataTreeBuilder.BoardWithBytes(this.thisProduction, "Commodore/C128/310378", ("Datasheets/6526.pdf", datasheet));

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Equal([ProductionPromotionFlowTests.OldManual], plan.Removals.Files);

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now,
                [ProductionPromotionFlowTests.OldManual],
                CancellationToken.None);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.False(File.Exists(this.InProduction(ProductionPromotionFlowTests.OldManual)));
            Assert.True(File.Exists(this.InProduction(stored)));
        }

        [Fact]
        public async Task Publishing_to_production_with_the_list_shown_removes_exactly_that_list()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now,
                [ProductionPromotionFlowTests.OldManual],
                CancellationToken.None);

            Assert.True(outcome.IsPublished, outcome.Error);
            // Said by the name the board knew it by.
            Assert.Equal([ProductionPromotionFlowTests.OldManualName], outcome.RemovedFiles);
            Assert.False(File.Exists(this.InProduction(ProductionPromotionFlowTests.OldManual)));
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.Sheet)));
            Assert.False(this.ProductionStillListsTheOldManual());
        }

        // ###########################################################################################
        // *** A FILE REPLACED UNDER ITS OWN NAME IS NO UNUSED FILE (code review, 2026-11-02). *** Its earlier
        // bytes go - that IS the replacing - but the board still lists the name. The answer named it, and
        // the audit line the board's History shows counted it, as "unused file(s) removed": what an
        // approval (ApprovePublishFlow) stopped saying the same day.
        // ###########################################################################################
        [Fact]
        public async Task A_file_replaced_under_its_own_name_is_no_unused_file_in_the_answer_or_the_History()
        {
            // BETA's sheet is another picture under the name the older stable board has it by.
            FakeSubmissionStore store = await this.PublishToBetaAsync(marker: "SHEET2");
            this.ProductionHasTheOlderBoard();
            var accounts = new FakeAccountStore();

            PromotionPlanOutcome plan = await this.Flow(store, accounts).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Equal(2, plan.Removals.Files.Count);

            PromotionOutcome outcome = await this.Flow(store, accounts).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now,
                plan.Removals.Files,
                CancellationToken.None);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.Equal([ProductionPromotionFlowTests.OldManualName], outcome.RemovedFiles);

            AuditEntry entry = Assert.Single(accounts.Audit, entry => entry.Action == ProductionPromotionFlow.PublishedAction);
            Assert.EndsWith("1 unused file(s) removed", entry.Detail);

            // Both went from the tree all the same.
            Assert.All(plan.Removals.Files, stored => Assert.False(File.Exists(this.InProduction(stored))));
        }

        // Nothing is copied and nothing removed when the list the maintainer saw is not the list the
        // promotion would now remove. An EMPTY list is a list: the maintainer was shown nothing.
        [Fact]
        public async Task Publishing_to_production_with_a_different_list_is_refused_and_nothing_is_copied()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now,
                shownRemovals: [],
                CancellationToken.None);

            Assert.False(outcome.IsPublished);
            Assert.True(outcome.IsConflict);
            Assert.Equal(ProductionPromotionFlow.RemovalsChangedMessage, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.OldManual)));
            Assert.True(this.ProductionStillListsTheOldManual());
        }

        // Production's board file is still the older one - nothing of BETA's arrived.
        private bool ProductionStillListsTheOldManual() =>
            BoardFiles.ReadDocument(this.InProduction(ProductionPromotionFlowTests.BoardFile))!.Files
                .Any(file => file.Name == ProductionPromotionFlowTests.OldManualName);

        // ###########################################################################################
        // *** NO LIST AT ALL IS AN OLDER MAINTAINER APPLICATION, NOT A CHANGED ONE (code review,
        // 2026-09-25). *** The current one always sends its list, empty or not; one built before
        // the list existed sends none. It used to be told the list had "changed since you opened
        // it" - false, and reopening changed nothing, so it could never publish and never learn why.
        // ###########################################################################################
        [Fact]
        public async Task A_review_application_that_sends_no_list_is_told_to_update_and_nothing_is_copied()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now,
                shownRemovals: null,
                CancellationToken.None);

            Assert.False(outcome.IsPublished);
            Assert.False(outcome.IsConflict);
            Assert.Equal(ApprovePublishFlow.RemovalsNotSentMessage, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.OldManual)));
            Assert.True(this.ProductionStillListsTheOldManual());
        }

        // -----------------------------------------------------------------------------------
        // A NEW board's row in production's drop-down lists (owner decision, 2026-09-27: "insert
        // at the same place").
        // -----------------------------------------------------------------------------------

        [Fact]
        public async Task Promoting_a_NEW_board_adds_its_row_to_productions_list_after_the_same_neighbour()
        {
            MasterListingRow first = new("Commodore VIC-20", "324003", "Commodore/VIC-20/324003/board.json", string.Empty);
            DataTreeBuilder.ListingMaster(this.thisProduction, first, ApprovePublishFlowTests.OtherListedBoard);

            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now);

            Assert.True(outcome.IsPublished, outcome.Error);

            // After the Amstrad board, as in BETA - and BETA's own row, names and notes included.
            Assert.Equal(
                [first, ApprovePublishFlowTests.OtherListedBoard, DataTreeBuilder.ListedIn(this.thisBeta)[1]],
                DataTreeBuilder.ListedIn(this.thisProduction));
            Assert.Equal("Commodore 64", DataTreeBuilder.ListedIn(this.thisProduction)[2].HardwareName);
        }

        // Production can list another board under the names BETA gave this one - refused on the
        // plan, with nothing copied.
        [Fact]
        public async Task A_board_production_lists_another_board_under_the_names_of_is_refused_before_anything_is_copied()
        {
            MasterListingRow sameNames = new("Commodore 64", "250407", "Commodore/C64/326298/board.json", string.Empty);
            DataTreeBuilder.ListingMaster(this.thisProduction, ApprovePublishFlowTests.OtherListedBoard, sameNames);

            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Contains("is already in the drop-down lists", plan.Refusal);

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now);

            Assert.False(outcome.IsPublished);
            Assert.False(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
        }

        // ###########################################################################################
        // A board neither list carries would reach production and be seen by nobody. Refused - and
        // shown on the plan before anybody presses the button - with nothing copied.
        // ###########################################################################################
        [Fact]
        public async Task A_board_neither_list_carries_is_refused_before_anything_is_copied()
        {
            DataTreeBuilder.ListingMaster(this.thisProduction, ApprovePublishFlowTests.OtherListedBoard);
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            // BETA's list loses the row (edited by hand, say) after the publish added it.
            DataTreeBuilder.ListingMaster(this.thisBeta, ApprovePublishFlowTests.OtherListedBoard);

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options());

            Assert.Contains("not in the drop-down lists", plan.Refusal);

            PromotionOutcome outcome = await this.Flow(store).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId,
                ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(),
                ProductionPromotionFlowTests.Now);

            Assert.False(outcome.IsPublished);
            Assert.False(File.Exists(this.InProduction(ProductionPromotionFlowTests.BoardFile)));
        }

        // ###########################################################################################
        // *** FOR NOW, ONLY THE ADMINISTRATOR PUBLISHES TO STABLE (owner request, 2026-10-05: "I do
        // not want to pollute the stable yet. Only me, as admin, should be able to publish to
        // stable"). *** ServerOptions.ProductionPublishingAdministratorsOnly, ON by default. A
        // maintainer still sees the board and its plan, and may push it back or reject it - only
        // the publish is closed to them.
        // ###########################################################################################

        // The default is what makes "for now" true on a server nobody re-configured: forgetting the
        // setting must leave stable closed to maintainers, not open.
        [Fact]
        public void A_server_not_told_otherwise_lets_only_administrators_publish_to_stable()
        {
            Assert.True(new ServerOptions().ProductionPublishingAdministratorsOnly);
        }

        [Fact]
        public async Task While_only_administrators_publish_a_maintainer_is_refused_and_nothing_arrives_in_stable()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            string hash = ProductionPromotionFlowTests.BetaHashOf(store);

            PromotionOutcome outcome = await this.Flow(store, ProductionPromotionFlowTests.AccountsWithAMaintainer()).PromoteAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, hash, this.Options(administratorsOnly: true), ProductionPromotionFlowTests.Now,
                [], CancellationToken.None);

            Assert.False(outcome.IsPublished);
            Assert.True(outcome.IsForbidden);
            Assert.Equal(StablePublishing.AdministratorsOnlyMessage, outcome.Error);
            Assert.False(Directory.Exists(this.InProduction("Commodore")));

            // Nor is half an approval left behind for the administrator's to complete.
            Assert.False(store.ProductionApprovals.ContainsKey((ProductionPromotionFlowTests.BoardId, hash)));
            Assert.False(store.ProductionBoards.ContainsKey(ProductionPromotionFlowTests.BoardId));
        }

        [Fact]
        public async Task While_only_administrators_publish_the_administrator_still_publishes_to_stable()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();

            PromotionOutcome outcome = await this.Flow(store, ProductionPromotionFlowTests.AccountsWithAMaintainer()).PromoteAsync(
                ProductionPromotionFlowTests.Admin(),
                ProductionPromotionFlowTests.BoardId, ProductionPromotionFlowTests.BetaHashOf(store),
                this.Options(administratorsOnly: true), ProductionPromotionFlowTests.Now, [], CancellationToken.None);

            Assert.True(outcome.IsPublished, outcome.Error);
            Assert.True(File.Exists(this.InProduction(ProductionPromotionFlowTests.Sheet)));
        }

        // ###########################################################################################
        // The plan is what CRT's button follows (ProductionPlanAnswer.CanPublish needs a null
        // refusal): a maintainer's carries the reason, the administrator's does not. Everything
        // else - the files, the removals - is still shown to the maintainer, who may push it back.
        // ###########################################################################################
        [Fact]
        public async Task While_only_administrators_publish_a_maintainers_plan_carries_the_reason_and_the_administrators_does_not()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            this.ProductionHasTheOlderBoard();
            ProductionPromotionFlow flow = this.Flow(store, ProductionPromotionFlowTests.AccountsWithAMaintainer());

            PromotionPlanOutcome maintainers = await flow.PlanAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, this.Options(administratorsOnly: true));

            Assert.False(maintainers.IsForbidden);
            Assert.Equal(StablePublishing.AdministratorsOnlyMessage, maintainers.Refusal);
            Assert.Equal([ProductionPromotionFlowTests.OldManual], maintainers.Removals.Files);

            PromotionPlanOutcome administrators = await flow.PlanAsync(
                ProductionPromotionFlowTests.Admin(), ProductionPromotionFlowTests.BoardId, this.Options(administratorsOnly: true));

            Assert.Null(administrators.Refusal);

            // Switched off, the maintainer's plan is as it always was.
            PromotionPlanOutcome open = await flow.PlanAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, this.Options(administratorsOnly: false));

            Assert.Null(open.Refusal);
        }

        // A plan refusal the maintainer CAN act on (placing the board) is still said, first.
        [Fact]
        public async Task While_only_administrators_publish_a_maintainer_is_still_told_the_plans_own_refusal_first()
        {
            DataTreeBuilder.ListingMaster(this.thisProduction, ApprovePublishFlowTests.OtherListedBoard);
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            DataTreeBuilder.ListingMaster(this.thisBeta, ApprovePublishFlowTests.OtherListedBoard);

            PromotionPlanOutcome plan = await this.Flow(store).PlanAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                ProductionPromotionFlowTests.BoardId, this.Options(administratorsOnly: true));

            Assert.StartsWith("This board is not in the drop-down lists", plan.Refusal, StringComparison.Ordinal);
            Assert.EndsWith(StablePublishing.AdministratorsOnlyMessage, plan.Refusal, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // The maintainer still SEES the board in the BETA queue - they may push it back or reject
        // it - but it never awaits them, so the tab's badge does not count work they cannot do.
        // ###########################################################################################
        [Fact]
        public async Task While_only_administrators_publish_the_list_shows_a_maintainer_the_board_but_never_as_awaiting_them()
        {
            FakeSubmissionStore store = await this.PublishToBetaAsync();
            ProductionPromotionFlow flow = this.Flow(store);

            ProductionListEntry maintainers = Assert.Single(await flow.ListEntriesAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                this.Options(administratorsOnly: true), ProductionPromotionFlowTests.Now));

            Assert.False(maintainers.AwaitsYou);

            // ...and says it waits for the administrator, so CRT does not call it "with the other
            // approver" - which the maintainer never was (code review, 2026-10-05).
            Assert.True(maintainers.WaitsForAdministrator);

            ProductionListEntry administrators = Assert.Single(await flow.ListEntriesAsync(
                ProductionPromotionFlowTests.Admin(), this.Options(administratorsOnly: true), ProductionPromotionFlowTests.Now));

            Assert.True(administrators.AwaitsYou);
            Assert.False(administrators.WaitsForAdministrator);

            ProductionListEntry open = Assert.Single(await flow.ListEntriesAsync(
                ProductionPromotionFlowTests.MaintainerOf(ProductionPromotionFlowTests.BoardId),
                this.Options(administratorsOnly: false), ProductionPromotionFlowTests.Now));

            Assert.True(open.AwaitsYou);
            Assert.False(open.WaitsForAdministrator);
        }
    }
}
