using CRT.Server.Handlers.Accounts;
using CRT.Server.Handlers.Collections;
using CRT.Server.Handlers.Email;
using CRT.Server.Tests.Fakes;
using Handlers.DataHandling;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // "Report content" on a collection's page (CollectionReports; owner request, 2026-11-30: "report it by a click [Report
    // content] - and then it should send an email to me with the link and some text explaining whey I receive the mail"): each
    // administrator is mailed the page, only a page everybody sees can be reported, and the gate keeps a click from becoming a
    // flood of mail.
    // ###########################################################################################
    public sealed class CollectionReportsTests
    {
        private static readonly DateTimeOffset Now = new(2026, 11, 30, 12, 0, 0, TimeSpan.Zero);

        private const string Site = "https://classic-repair-toolbox.dk";

        private const string Reader = "198.51.100.7";

        private readonly FakeCollectionStore thisStore = new();

        private readonly FakeAccountStore thisAccounts = new();

        private readonly FakeEmailSender thisMailer = new();

        private readonly CollectionReportGate thisGate = new();

        public CollectionReportsTests()
        {
            this.thisAccounts.Accounts[1] = Account(1, "dennis@example.com", "Dennis", administrator: true);
            this.thisAccounts.Accounts[2] = Account(2, "second@example.com", "Second", administrator: true);
            this.thisAccounts.Accounts[3] = Account(3, "bo@example.com", "Bo");
        }

        private static AccountRecord Account(long id, string email, string name, bool administrator = false) =>
            new(id, email, email, "hash", name, IsVerified: true, administrator, IsLocked: false, Now.AddDays(-10), null);

        private CollectionRecord Shared(string id, string? title = "No picture after changing the PLA")
        {
            var collection = new CollectionRecord(
                id, new string('f', 64), "Commodore 64", "250407", "PAL", title, null, [], Now.AddDays(-1), Now.AddDays(-1), Now.AddYears(1),
                null, null,
                [new CollectionImageRecord(new CollectionImageEntry(new string('a', 64), "U7", "12", null, null, null, null, null, null, Now), 800, 480)],
                1);

            this.thisStore.Collections[id] = collection;
            return collection;
        }

        private Task<CollectionReportOutcome> ReportAsync(string id, string? connection = Reader, DateTimeOffset? when = null, IEmailSender? mailer = null) =>
            CollectionReports.ReportAsync(id, connection, this.thisGate, this.thisStore, this.thisAccounts, mailer ?? this.thisMailer, Site, when ?? Now, null, CancellationToken.None);

        [Fact]
        public async Task A_report_mails_each_administrator_the_page_and_why_it_came()
        {
            this.Shared("k7mq3x9vbn2p");

            CollectionReportOutcome outcome = await this.ReportAsync("k7mq3x9vbn2p");

            Assert.Equal(CollectionReportVerdict.Reported, outcome.Verdict);
            Assert.Equal(["dennis@example.com", "second@example.com"], this.thisMailer.Sent.Select(mail => mail.ToAddress).Order());

            EmailMessage mail = this.thisMailer.Sent.Single(sent => sent.ToAddress == "dennis@example.com");

            Assert.Equal("A shared oscilloscope collection was reported", mail.Subject);
            Assert.StartsWith("Hi Dennis,", mail.Body, StringComparison.Ordinal);
            Assert.Contains("[No picture after changing the PLA], 1 capture of Commodore 64 - 250407 (PAL)", mail.Body, StringComparison.Ordinal);
            Assert.Contains($"{Site}/collections/k7mq3x9vbn2p", mail.Body, StringComparison.Ordinal);
            Assert.Contains("You receive this mail because you are an administrator of Classic Repair Toolbox", mail.Body, StringComparison.Ordinal);

            // The way to delete it: signed in, back on its page.
            Assert.Contains($"{Site}/account/sign-in?return=%2Fcollections%2Fk7mq3x9vbn2p", mail.HtmlBody, StringComparison.Ordinal);
        }

        // A page reported by many on one day is one mail - the later readers are told the administrator knows.
        [Fact]
        public async Task A_page_is_mailed_about_once_a_day()
        {
            this.Shared("k7mq3x9vbn2p");

            Assert.Equal(CollectionReportVerdict.Reported, (await this.ReportAsync("k7mq3x9vbn2p")).Verdict);
            Assert.Equal(CollectionReportVerdict.ToldAlready, (await this.ReportAsync("k7mq3x9vbn2p", "203.0.113.9")).Verdict);
            Assert.Equal(2, this.thisMailer.Sent.Count);

            Assert.Equal(CollectionReportVerdict.Reported, (await this.ReportAsync("k7mq3x9vbn2p", when: Now.AddDays(1).AddMinutes(1))).Verdict);
            Assert.Equal(4, this.thisMailer.Sent.Count);
        }

        // None, deleted, its time up, or its sharing stopped: there is no page anybody sees to report - and nothing is counted.
        [Fact]
        public async Task Only_a_page_everybody_sees_can_be_reported()
        {
            this.Shared("dddddddddddd");
            this.thisStore.Collections["dddddddddddd"] = this.thisStore.Collections["dddddddddddd"] with { DeletedUtc = Now.AddHours(-1), DeletedReason = CollectionDeletedReasons.Owner };
            this.Shared("ssssssssssss");
            this.thisStore.Collections["ssssssssssss"] = this.thisStore.Collections["ssssssssssss"] with { UnsharedUtc = Now.AddHours(-1) };
            this.Shared("eeeeeeeeeeee");
            this.thisStore.Collections["eeeeeeeeeeee"] = this.thisStore.Collections["eeeeeeeeeeee"] with { DeleteAtUtc = Now.AddHours(-1) };

            foreach (string id in new[] { "nnnnnnnnnnnn", "dddddddddddd", "ssssssssssss", "eeeeeeeeeeee", "../../etc" })
            {
                CollectionReportOutcome outcome = await this.ReportAsync(id);

                Assert.Equal(CollectionReportVerdict.NotFound, outcome.Verdict);
                Assert.Null(outcome.Collection);
            }

            Assert.Empty(this.thisMailer.Sent);

            this.Shared("k7mq3x9vbn2p");
            Assert.Equal(CollectionReportVerdict.Reported, (await this.ReportAsync("k7mq3x9vbn2p")).Verdict);
        }

        // A report no mail could be handed over for reached nobody: the reader is told, and the page may be reported again.
        [Fact]
        public async Task A_report_no_mail_went_for_is_not_counted_as_made()
        {
            this.Shared("k7mq3x9vbn2p");

            Assert.Equal(CollectionReportVerdict.NotSent, (await this.ReportAsync("k7mq3x9vbn2p", mailer: new RefusingSender())).Verdict);
            Assert.Equal(CollectionReportVerdict.Reported, (await this.ReportAsync("k7mq3x9vbn2p")).Verdict);

            // No administrator to mail is no report either.
            this.Shared("zzzzzzzzzzzz");
            this.thisAccounts.Accounts.Remove(1);
            this.thisAccounts.Accounts.Remove(2);

            Assert.Equal(CollectionReportVerdict.NotSent, (await this.ReportAsync("zzzzzzzzzzzz")).Verdict);
        }

        // ---- The gate ---------------------------------------------------------------------------

        [Fact]
        public void One_connection_reports_at_most_its_day_s_worth()
        {
            for (int i = 0; i < CollectionReportGate.MaximumPerConnectionPerDay; i++)
                Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide($"collection{i:00}", Reader, Now));

            Assert.Equal(CollectionReportDecision.NoMoreToday, this.thisGate.Decide("collection99", Reader, Now));
            Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide("collection99", "203.0.113.9", Now));

            // A day on, the connection may report again.
            Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide("collection98", Reader, Now.AddDays(1).AddSeconds(1)));
        }

        [Fact]
        public void Everybody_together_makes_at_most_the_day_s_mails()
        {
            for (int i = 0; i < CollectionReportGate.MaximumMailsPerDay; i++)
                Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide($"collection{i:000}", $"198.51.100.{i}", Now));

            Assert.Equal(CollectionReportDecision.NoMoreToday, this.thisGate.Decide("collectionxx", "203.0.113.9", Now));

            // A page mailed about today is still answered as told.
            Assert.Equal(CollectionReportDecision.ToldAlready, this.thisGate.Decide("collection000", "203.0.113.9", Now));
        }

        [Fact]
        public void A_report_let_go_of_may_be_mailed_again()
        {
            Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide("k7mq3x9vbn2p", Reader, Now));

            this.thisGate.LetGo("k7mq3x9vbn2p", Now);

            Assert.Equal(CollectionReportDecision.Mail, this.thisGate.Decide("k7mq3x9vbn2p", "203.0.113.9", Now.AddMinutes(1)));
        }

        // A mail system that cannot take the mail at all.
        private sealed class RefusingSender : IEmailSender
        {
            public Task<bool> SendAsync(EmailMessage message, CancellationToken cancellationToken = default) =>
                throw new InvalidOperationException("The outbox could not be written.");
        }
    }
}
