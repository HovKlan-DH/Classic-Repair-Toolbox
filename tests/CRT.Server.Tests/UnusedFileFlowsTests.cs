using CRT.Server.Configuration;
using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Submissions;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using Xunit;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // UnusedFileFlows - the administrator's "Unused files" screen (2026-09-25): the list per tree,
    // and removing the files the administrator chose, with the manifest rewritten and an audit
    // row naming every file. Only an administrator may remove; the negative test is first.
    // ###########################################################################################
    [Collection("BoardFiles")]
    public sealed class UnusedFileFlowsTests : IDisposable
    {
        private static readonly DateTimeOffset Now = new(2026, 9, 25, 12, 0, 0, TimeSpan.Zero);

        private readonly string thisRoot = Path.Combine(Path.GetTempPath(), "crt-unused-flows", Guid.NewGuid().ToString("N"));
        private readonly string thisData;
        private readonly string thisManifest;

        // A CRT 4.0 tree (2026-10-25): the board lists "sheet1.png"; a stored file no board lists
        // lies beside it.
        private static readonly string Cited = DataTreeBuilder.Stored("sheet", "sheet1.png");
        private static readonly string Orphan = DataTreeBuilder.Stored("7408 picture", "7408.jpg");

        public UnusedFileFlowsTests()
        {
            this.thisData = Path.Combine(this.thisRoot, "app-data-v4-BETA", "Data");
            this.thisManifest = Path.Combine(this.thisRoot, "app-data-v4-BETA", "dataChecksums.json");

            DataTreeBuilder.Master(this.thisData, DataTreeBuilder.BoardId);
            DataTreeBuilder.Board(this.thisData, DataTreeBuilder.BoardId, ("sheet1.png", "sheet"));
            DataTreeBuilder.StoreOnly(this.thisData, "7408.jpg", "7408 picture");
        }

        public void Dispose()
        {
            try
            {
                Directory.Delete(this.thisRoot, recursive: true);
            }
            catch (IOException)
            {
            }
        }

        private ServerOptions Options() => new()
        {
            DataTreeRoot = this.thisData,
            ManifestPath = this.thisManifest,
            PublicDataBaseUrl = "https://example.com/app-data-BETA/Data"
        };

        private UnusedFileFlows.DataTree Beta()
        {
            Assert.True(UnusedFileFlows.TryResolve("beta", this.Options(), out UnusedFileFlows.DataTree? tree, out string error), error);
            return tree!;
        }

        private static ReviewAccess Access(bool administrator) =>
            ReviewAccess.For(
                new AccountRecord(1, "a@example.com", "a@example.com", "hash", "A",
                    IsVerified: true, IsAdministrator: administrator, IsLocked: false, UnusedFileFlowsTests.Now, null),
                administrator ? [] : [DataTreeBuilder.BoardId]);

        [Fact]
        public async Task A_maintainer_cannot_remove_unused_files_and_nothing_is_touched()
        {
            var accounts = new FakeAccountStore();

            UnusedFileRemoval removal = await UnusedFileFlows.RemoveAsync(
                UnusedFileFlowsTests.Access(administrator: false), this.Beta(), [UnusedFileFlowsTests.Orphan],
                new PublishLock(), accounts, NullLogger.Instance, UnusedFileFlowsTests.Now);

            Assert.Empty(removal.Removed);
            Assert.Equal(UnusedFileFlows.AdministratorOnly, removal.NotDoneBecause);
            Assert.True(File.Exists(DataTreeBuilder.Full(this.thisData, UnusedFileFlowsTests.Orphan)));
            Assert.Empty(accounts.Audit);
        }

        [Fact]
        public void The_list_names_every_unused_file_with_its_size()
        {
            UnusedFileListing listing = UnusedFileFlows.List(this.Beta());

            Assert.True(listing.IsComplete, string.Join(" ", listing.Problems));
            UnusedFileEntry entry = Assert.Single(listing.Files);
            Assert.Equal(UnusedFileFlowsTests.Orphan, entry.Path);
            Assert.Equal(new FileInfo(DataTreeBuilder.Full(this.thisData, UnusedFileFlowsTests.Orphan)).Length, entry.SizeBytes);
            Assert.Equal("beta", listing.Tree);

            // Where the tree is published, so the Maintainer tab's tree can show and open the file
            // (2026-10-04).
            Assert.Equal(this.Beta().PublicBaseUrl, listing.PublicDataUrl);
        }

        // Clients are told by the manifest: until it is rewritten they keep being offered a file
        // that is gone. And the audit row names what went.
        [Fact]
        public async Task The_administrator_removes_the_chosen_files_the_manifest_forgets_them_and_the_audit_names_them()
        {
            var accounts = new FakeAccountStore();

            UnusedFileRemoval removal = await UnusedFileFlows.RemoveAsync(
                UnusedFileFlowsTests.Access(administrator: true), this.Beta(), [UnusedFileFlowsTests.Orphan],
                new PublishLock(), accounts, NullLogger.Instance, UnusedFileFlowsTests.Now);

            Assert.Equal([UnusedFileFlowsTests.Orphan], removal.Removed);
            Assert.False(File.Exists(DataTreeBuilder.Full(this.thisData, UnusedFileFlowsTests.Orphan)));

            string manifest = File.ReadAllText(this.thisManifest);
            Assert.Contains(UnusedFileFlowsTests.Cited, manifest, StringComparison.Ordinal);
            Assert.DoesNotContain(UnusedFileFlowsTests.Orphan, manifest, StringComparison.Ordinal);

            AuditEntry audit = Assert.Single(accounts.Audit);
            Assert.Equal(UnusedFileFlows.RemovedAction, audit.Action);
            Assert.Equal("beta", audit.Subject);
            Assert.Contains(UnusedFileFlowsTests.Orphan, audit.Detail, StringComparison.Ordinal);
        }

        // ###########################################################################################
        // The files are gone once the remover has run, so nothing after it may say otherwise (code
        // review, 2026-12-07): the audit was written on the request's token, and a request ended
        // in that moment - the administrator's CRT closed - threw, the files gone with no audit row
        // naming them and no answer saying so.
        // ###########################################################################################
        [Fact]
        public async Task A_request_ended_once_the_files_are_gone_still_audits_them_and_says_what_went()
        {
            var accounts = new FakeAccountStore();
            using var request = new CancellationTokenSource();

            // The remover logs what it removed as the last thing it does; the request ends there.
            var logger = new CancellingLogger(request, "unused file(s)");

            UnusedFileRemoval removal = await UnusedFileFlows.RemoveAsync(
                UnusedFileFlowsTests.Access(administrator: true), this.Beta(), [UnusedFileFlowsTests.Orphan],
                new PublishLock(), accounts, logger, UnusedFileFlowsTests.Now, request.Token);

            Assert.True(request.IsCancellationRequested);
            Assert.Equal([UnusedFileFlowsTests.Orphan], removal.Removed);
            AuditEntry audit = Assert.Single(accounts.Audit);
            Assert.Contains(UnusedFileFlowsTests.Orphan, audit.Detail, StringComparison.Ordinal);
        }

        // A database that cannot take the audit row cannot bring the files back either: the answer
        // still says what went, and the failure is logged as an error (code review, 2026-12-07).
        [Fact]
        public async Task An_audit_that_cannot_be_written_still_answers_what_was_removed_and_is_logged()
        {
            var accounts = new FakeAccountStore { FailAuditWrites = true };
            using var never = new CancellationTokenSource();
            var logger = new CancellingLogger(never, "a message no line holds");

            UnusedFileRemoval removal = await UnusedFileFlows.RemoveAsync(
                UnusedFileFlowsTests.Access(administrator: true), this.Beta(), [UnusedFileFlowsTests.Orphan],
                new PublishLock(), accounts, logger, UnusedFileFlowsTests.Now);

            Assert.Equal([UnusedFileFlowsTests.Orphan], removal.Removed);
            Assert.False(File.Exists(DataTreeBuilder.Full(this.thisData, UnusedFileFlowsTests.Orphan)));
            Assert.Contains(LogLevel.Error, logger.Levels);
        }

        // A logger that ends a request when a line containing its words is logged, and keeps the
        // level of every line.
        private sealed class CancellingLogger(CancellationTokenSource request, string words) : ILogger
        {
            public List<LogLevel> Levels { get; } = [];

            public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

            public bool IsEnabled(LogLevel logLevel) => true;

            public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
            {
                this.Levels.Add(logLevel);

                if (formatter(state, exception).Contains(words, StringComparison.Ordinal))
                    request.Cancel();
            }
        }

        [Fact]
        public void Production_is_refused_while_publishing_to_it_is_not_switched_on()
        {
            Assert.False(UnusedFileFlows.TryResolve("production", this.Options(), out _, out string error));
            Assert.Equal(ProductionPromotionFlow.NotConfiguredMessage, error);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("../etc")]
        [InlineData("prod")]
        public void Anything_but_beta_or_production_is_refused(string? name)
        {
            Assert.False(UnusedFileFlows.TryResolve(name, this.Options(), out UnusedFileFlows.DataTree? tree, out _));
            Assert.Null(tree);
        }
    }
}
