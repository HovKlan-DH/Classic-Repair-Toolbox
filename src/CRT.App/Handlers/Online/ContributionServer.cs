using System;
using System.IO;
using CRT;
using Handlers.DataHandling;

namespace Handlers.Online
{
    // ###########################################################################################
    // THE CONTRIBUTION SERVICE'S TEST INSTANCE, AS CRT SEES IT (owner decisions, 2026-10-25: "We
    // need the test server"; and 2026-11-09: every pre-release talks to it, every release to the live
    // service). A CRT whose version is an alpha or a beta submits to it and signs in to it
    // (RootUrlFor, AppConfig.ContributionServerRootUrl) - and SENDS IT ITS USAGE STATISTICS TOO, the
    // check-in and the board views (owner decision, 2026-12-14: they went to the live service until
    // then, which a pre-release can be ahead of - CRT 4.1's anonymous check-in reached a live service
    // still storing addresses - so a pre-release's use is no longer counted on the Fun facts page).
    // Feedback still goes to the live service: it is the project owner's mail.
    //
    //   - WHAT CRT REMEMBERS OF A SERVICE IS KEPT PER SERVICE (FileNameFor). The Maintainer tab's
    //     sign-in (ReviewSessionStore) and the receipts of what was sent (SubmissionReceiptStore)
    //     mean nothing to another service: a token, and submission numbers, are one database's.
    //     Shared with the live files - which a release reads and writes too - a pre-release would send
    //     the live token to the test instance and forget it on the 401, signing the release out (and
    //     the release the same the other way), and would ask the test instance about live submissions.
    //   - A RELEASE NEVER TALKS TO IT: the version decides, so there is nothing to set back by hand.
    //   - THE SCREENS THAT TALK TO IT SAY SO: the Maintainer tab's sign-in (its accounts are its
    //     own) and the Submit dialog (what it publishes is test data).
    // ###########################################################################################
    public static class ContributionServer
    {
        // ###########################################################################################
        // Whether a CRT built as `informationalVersion` is a release: a version with no "-" pre-release
        // tag before any "+" build metadata. "4.0.0" is; "4.0.0-alpha.4", "4.1.0-beta.2+7f3a2c1" and no
        // version at all are not.
        // ###########################################################################################
        public static bool IsRelease(string? informationalVersion)
        {
            string version = (informationalVersion ?? string.Empty).Split('+')[0].Trim();
            return version.Length > 0 && !version.Contains('-');
        }

        // ###########################################################################################
        // The contribution service a CRT built as `informationalVersion` talks to (owner decision,
        // 2026-11-09): the live one (port 5199 behind Apache) for a release, the test instance (5198)
        // for an alpha or a beta.
        // ###########################################################################################
        public static string RootUrlFor(string? informationalVersion) =>
            ContributionServer.IsRelease(informationalVersion) ? AppConfig.CrtServerRootUrl : AppConfig.TestServerRootUrl;

        // ###########################################################################################
        // *** THE CHECK-IN AND THE BOARD VIEWS GO THE SAME WAY (owner decision, 2026-12-14). *** A release's to the live
        // service, an alpha's or a beta's to the test instance - whose database counts them, never the live one the Fun facts
        // page reads. What CRT remembers of them is kept per service too (UserSettings' check-in day, BoardViewReporter's
        // file), as the two are one computer's in two databases.
        // ###########################################################################################
        public static string CheckInUrlFor(string? informationalVersion) =>
            ContributionServer.RootUrlFor(informationalVersion) + "/api/" + CheckInContract.PathUnderApi;

        public static string BoardViewsUrlFor(string? informationalVersion) =>
            ContributionServer.RootUrlFor(informationalVersion) + "/api/" + BoardViewContract.PathUnderApi;

        // ###########################################################################################
        // *** AND THE DATA IT DOWNLOADS, BY THE SAME RULE (owner decisions, 2026-11-09: "we need to have a new
        // data source for the test server, so it does not mix data with the real server", and an alpha or a beta
        // downloads "The test server's"). *** A release reads the live service's 4.0 trees, an alpha or a beta the
        // test instance's own - so what the test instance publishes is seen by the testers, and never by anybody
        // else. `betaSource`: the tree's BETA source ("Download data from the BETA source"), else its stable one.
        // The manifest URL; every file's address comes from the manifest (OnlineServices).
        // ###########################################################################################
        public static string ChecksumsUrlFor(string? informationalVersion, bool betaSource) =>
            (ContributionServer.IsRelease(informationalVersion) ? AppConfig.LiveDataRootUrl : AppConfig.TestDataRootUrl) +
            (betaSource ? "-BETA" : string.Empty) +
            "/dataChecksums.json";

        // What a file of the test instance's own carries before its extension.
        public const string TestFileSuffix = "-test";

        // ###########################################################################################
        // The file to keep `fileName` in for the service CRT talks to: as it is for the live
        // service, "submissions-test.json" for "submissions.json" while it is the test instance.
        // ###########################################################################################
        public static string FileNameFor(string fileName, bool testServer)
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(fileName);

            return testServer
                ? Path.GetFileNameWithoutExtension(fileName) + ContributionServer.TestFileSuffix + Path.GetExtension(fileName)
                : fileName;
        }

        // The same for the service this CRT is built to talk to.
        public static string FileNameFor(string fileName) =>
            ContributionServer.FileNameFor(fileName, AppConfig.UsesTestServer);

        // ###########################################################################################
        // *** A DRAFT IS RETIRED AGAINST THE TEST INSTANCE'S STABLE DATA TOO (owner decision, 2026-11-14: "Retire on
        // test server too"). *** From 2026-10-25 (code review) a pre-release kept every draft whose work reached the test
        // instance's stable data, as the only lasting copy of work the live data never gets; since 2026-11-09 a
        // pre-release also READS the test instance's data, and a draft fully published there stayed on screen as "0
        // rows changed" with nothing to do. Main.RetirePublishedDraftsAsync asks nothing of the service any more.
        // ###########################################################################################

        // Above the Maintainer tab's sign-in, while CRT talks to the test instance.
        public const string SignInNote =
            "This pre-release of CRT signs in to the test server. It has accounts of its own: " +
            "your account on the live server does not work here, and nothing done here reaches the live data.";

        // In the Submit dialog, while CRT talks to the test instance. It no longer says the draft is kept: once the work is in
        // the test server's stable data, the draft goes as it does on a release (above).
        public const string SubmitNote =
            "This pre-release of CRT sends your changes to the test server. What is published there is " +
            "test data: everybody else keeps the live data.";

        // Under the "Configuration" tab's "Usage statistics", while CRT talks to the test instance (2026-12-14) - the text above
        // it says what they are for, which a pre-release's are not.
        public const string UsageStatisticsNote =
            "This pre-release of CRT sends the usage statistics to the test server, so they are not counted on the Fun facts page.";
    }
}
