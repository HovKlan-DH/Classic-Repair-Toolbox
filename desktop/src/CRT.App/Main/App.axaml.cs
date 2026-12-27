using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using Avalonia.Media;
using Avalonia.Threading;
using Handlers.DataHandling;
using Handlers.MaintainerHandling;
using Handlers.OnlineHandling;
using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;

namespace CRT
{
    // ###########################################################################################
    // Central configuration — all tunable application values are defined here.
    // Referenced by: OnlineServices, DataManager, UpdateService, Main, Logger.
    // ###########################################################################################
    public static class AppConfig
    {
        // ===== Simulation ==========================================================================
        // The build configuration does NOT change what the application does. Simulations are runtime
        // switches parsed from the command line — see SimulationOptions — so a DEBUG build and a
        // RELEASE build given the same arguments behave identically.

        // Version the simulated update claims to be, unless "--simulate-update=<version>" overrides it.
        // Used by: SimulationOptions.Parse, UpdateService.PendingVersion
        public const string SimulatedUpdateVersion = "99.0.0";

        // ===== App Identity ========================================================================

        // Short application code name used for User-Agent headers and API control payloads.
        // Used by: OnlineServices
        public const string AppShortName = "CRT";

        // Name of the local AppData subfolder used for data and log storage.
        // Used by: DataManager.AppFolder, Logger.Initialize
        public const string AppFolderName = "Classic-Repair-Toolbox";

        // Name of the log file written inside the AppFolderName directory.
        // Used by: Logger.Initialize
        public const string LogFileName = "Classic-Repair-Toolbox.log";

        // Name of the crash file written inside the AppFolderName directory, alongside the log.
        //
        // Deliberately a SEPARATE file from LogFileName, because the two have opposite lifetimes:
        // the log is truncated on every launch, and a user reporting a crash has almost always
        // relaunched the application before they get around to sending anything - which erases the
        // very thing they were asked for. The crash file is only ever appended to, so it survives
        // any number of restarts and holds every crash the installation has ever had.
        // Used by: CrashLogger.ResolveCrashFilePath
        public const string CrashFileName = "Classic-Repair-Toolbox.crash.log";
        
        // Name of the JSON file storing user preferences. Stored alongside the log file.
        // Used by: UserSettings.Load
        public const string SettingsFileName = "Classic-Repair-Toolbox.settings.json";

        // Name of the JSON file storing custom drawn polyline traces. Stored alongside the log file.
        // Used by: TraceStorage.Load
        public const string TracesFileName = "Classic-Repair-Toolbox.traces.json";

        // Name of the local folder holding worklog workbooks (repair jobs) and their entries. Stored
        // alongside the log file, but deliberately its own subfolder: worklog data is purely local
        // and must never be synced like "Data" nor mixed in with settings/log files. Overridden
        // entirely by "--workbooks-root=", the same idea as "--data-root=" for the synced Data folder.
        // Used by: WorklogManager.Load
        public const string WorklogFolderName = "Workbooks";

        // Name of the local folder holding drafted, unpublished board edits, mirroring "Data/"'s
        // own Manufacturer/Hardware/Board structure one board at a time. Stored alongside the log
        // file, next to "Workbooks" - purely local, never synced, never written to by anything
        // touching "Data/". Overridden entirely by "--drafts-root=", the same idea as
        // "--data-root="/"--workbooks-root=" for their own folders.
        // Used by: DraftManager.Load
        public const string DraftsFolderName = "Drafts";

        // Name of the local data folder - the synced copy of the online data tree. "Data", as in CRT 3
        // (owner request, 2026-11-22: "we keep using that folder" - the 4.0 pre-releases used "Data v4"
        // beside it). At the first 4.0 launch CRT 3's Excel tree in it is set aside as
        // Crt3DataFolderName, a pre-release's "Data v4" (PreReleaseDataFolderName) takes its place,
        // and the set-aside folder is deleted once everything in it is taken over (DataFolders).
        // A new "Data" is seeded from the install package instead of downloading a gigabyte.
        // Overridden entirely by "--data-root=".
        // Used by: DataFolders
        public const string DataFolderName = "Data";
        public const string PreReleaseDataFolderName = "Data v4";
        public const string Crt3DataFolderName = "Data CRT 3";

        // Where a board's KiCad files are copied under their own names for the loaders - a cache,
        // rebuilt from the data whenever it is missing (BoardKiCadFolder). In the user's OWN app
        // data folder, beside "Data" (code review, 2026-10-25): under the temporary folder - the
        // shared /tmp on Linux - another account could make the copy's folder a link, and the copy
        // deletes every file there it does not want.
        // How much the renderer may keep on the graphics card - a large board's schematic image is about
        // 50 MB decoded, Avalonia's own room some 28 MB (Program.SkiaOptionsForCrt; 2026-11-16).
        // Used by: Program.BuildAvaloniaApp
        public const long GpuPictureBytes = 256L * 1024 * 1024;

        // How long after a change the settings file is written, off the UI thread - every change in
        // between written with it (UserSettings.Save, DeferredTextFile; 2026-11-16).
        // Used by: UserSettings
        public static readonly TimeSpan SettingsWriteDelay = TimeSpan.FromMilliseconds(300);

        // Used by: Main.KiCadRawPathsFor, KiCadDataPanel, Main.SweepKiCadCopiesSoon
        public static string KiCadCacheFolder => KiCadCacheFolderForTests ?? DefaultKiCadCacheFolder;

        public static string DefaultKiCadCacheFolder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            AppFolderName,
            "KiCad cache");

        // A test process's own folder (2026-11-16, performance walkthrough): the suite copied every
        // test board's KiCad files into the user's real cache, where nothing ever took them away.
        // Set once, as a test assembly loads (desktop/tests/CRT.App.Tests/Shared/TestKiCadCache.cs).
        internal static string? KiCadCacheFolderForTests { get; set; }

        // Where a scope capture waits until it is in the draft or a collection - in the user's OWN app
        // data folder, for the KiCad cache's reason (code review, 2026-10-26): under the shared /tmp
        // another account could swap the screenshot before it went in.
        // Used by: ScopeCaptureFiles (IBaselineCaptureHost.cs)
        public static string ScopeCaptureWaitFolder => ScopeCaptureWaitFolderForTests ?? DefaultScopeCaptureWaitFolder;

        public static string DefaultScopeCaptureWaitFolder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            AppFolderName,
            "Scope captures waiting");

        // A test process's own folder, as the KiCad cache's (code review, 2026-11-21: the capture tests wrote their screens into
        // the user's real folder, where one a failing test left stayed). Set as a test assembly loads (TestScopeCaptures.cs).
        internal static string? ScopeCaptureWaitFolderForTests { get; set; }

        // Where an IC test's vectors are written for minipro to read, and deleted after (code review, 2026-12-07, Security): in the
        // user's OWN app data folder, for the KiCad cache's reason - under the shared /tmp another account could own the folder,
        // swap the vectors so a faulty chip read as good, or leave one this account cannot write into, so no chip could be tested.
        // Used by: IcTestService
        public static string IcTestFolder => IcTestFolderForTests ?? DefaultIcTestFolder;

        public static string DefaultIcTestFolder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            AppFolderName,
            "IC tests");

        // A test process's own folder (TestIcTestFolder.cs), as the scope captures'.
        internal static string? IcTestFolderForTests { get; set; }

        // Where oscilloscope collections are kept on this computer until shared, and after (2026-11-26; CollectionStore) - one
        // folder each, its captures in it by checksum. In the user's own app data folder, as everything CRT keeps of theirs.
        // PER SERVICE (code review, 2026-11-27): "Collections" for a release, "Collections-test" for a pre-release, whose server
        // ids are the test instance's (ContributionServer.FileNameFor; CollectionStore.TakesOverEarlierFolder says how the 4.1.0
        // pre-releases' folder moves). A test never touches it: it hands CollectionStore a folder of its own.
        // Used by: Main.Collections.cs
        public const string CollectionsFolderName = "Collections";

        public static string CollectionsFolder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            AppFolderName,
            Handlers.Online.ContributionServer.FileNameFor(CollectionsFolderName));

        // The folder the 4.1.0 pre-releases kept their collections in - a release's own since - or null when this CRT takes over
        // nothing (CollectionStore.TakesOverEarlierFolder).
        public static string? CollectionsFolderToTakeOver =>
            Handlers.Collections.CollectionStore.TakesOverEarlierFolder(UsesTestServer, AppDisplayVersionString)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), AppFolderName, CollectionsFolderName)
                : null;

        // Where the Maintainer tab saves a file from the server to open it - in the user's OWN app
        // data folder, for the same reason (code review, 2026-11-02: under the shared /tmp another
        // account could make the folder first, read a contributor's files there, or swap one between
        // the write and the launch).
        // Used by: OpenedFiles
        public static string MaintainerOpenedFilesFolder => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            AppFolderName,
            "Maintainer opened files");

        // Name of the folder CRT 3.1 to 4.0 saved oscilloscope captures in unless the user picked another
        // (nothing saves there since 2026-12-06). Beside "Workbooks" and "Drafts", NOT inside "Data": until 2026-10-13
        // the default was the data folder itself, which "Allow deletion of orphan and non-used
        // files" cleans - so every capture was deleted at the next launch with that box ticked
        // (OscilloscopeCaptureRelocation moves the ones already there).
        // Used by: UserSettings.OscilloscopeImageFolder
        public const string OscilloscopeImagesFolderName = "Oscilloscope images";

        // Name of the folder holding a board's raw KiCad files, directly inside the board's own
        // folder ("Commodore/C64/250407/KiCad data/"). The app discovers its contents by name with
        // nothing to register, so this string IS the contract with contributors - see
        // Assets/Wiki/Add-new-board-with-KiCad-data.md, which names it too.
        //
        // A drafted board keeps the same folder name under its own draft Files/ folder, so
        // importing KiCad data and later publishing it need no path rewriting.
        // Used by: DataManager (sync protection, orphan cleanup), Main.KiCadRawPathsFor,
        // KiCadDataPanel's KiCad import.
        public const string KiCadDataFolderName = "KiCad data";

        // Name of the JSON file holding one record, used at all three levels of the Workbooks
        // folder: the root's own bookkeeping, one workbook ("Workbooks/workbook_1/index.json"), and
        // one worklog inside it ("Workbooks/workbook_1/worklog_2/index.json").
        //
        // ONE FILE PER RECORD, IN THAT RECORD'S OWN FOLDER, is the whole storage model: there is no
        // file listing workbooks and none listing worklogs, so deleting a folder is how either is
        // removed and there is never a separate list left holding a row for something that is gone.
        // Used by: WorklogManager
        public const string WorklogIndexFileName = "index.json";

        // Prefix and suffix for the versioned main file listing every board and oscilloscope - in
        // CRT 4.0 the data tree's "Classic-Repair-Toolbox.v4.0.0.json" (DataTreeLayout.MainFileName;
        // 2026-10-24). The newest at or below CRT's own version is read.
        // Used by: DataManager.InitializeAsync, DataManager.LoadMainExcel
        public const string MainExcelFileNamePrefix = "Classic-Repair-Toolbox.v";
        public const string MainExcelFileSuffix = ".json";

        // The main file looked for when no versioned one is found - the 4.0 tree's own.
        // Used by: DataManager.InitializeAsync, DataManager.LoadMainExcel
        public const string MainExcelFileName = DataTreeLayout.MainFileName;

        // ===== Online Services =====================================================================

        // URL to the JSON manifest listing all data files and their SHA-256 checksums - CRT 4.0's
        // own trees (2026-10-24): an installed 3.x downloads every file ITS manifest lists, so the
        // 4.0 data lives beside the frozen Excel trees, never among them (DataTreeLayout).
        //
        // WHICH 4.0 TREES FOLLOWS THE VERSION, as the contribution service does (owner decisions,
        // 2026-11-09 - ContributionServer.ChecksumsUrlFor): a release reads the live service's trees
        // (app-data-v4, app-data-v4-BETA), an alpha or a beta the test instance's own (app-data-v4-test,
        // app-data-v4-test-BETA). Properties for AppDisplayVersionString's sake (ContributionServerRootUrl).
        // Used by: OnlineServices.FetchManifestAsync
        public const string LiveDataRootUrl = "https://classic-repair-toolbox.dk/app-data-v4";
        public const string TestDataRootUrl = "https://classic-repair-toolbox.dk/app-data-v4-test";

        public static string ChecksumsUrl => Handlers.Online.ContributionServer.ChecksumsUrlFor(AppDisplayVersionString, betaSource: false);
        public static string ChecksumsUrl_test => Handlers.Online.ContributionServer.ChecksumsUrlFor(AppDisplayVersionString, betaSource: true);

        // URL for the daily check-in, at launch and on each later day CRT stays open - the live service's for a release, the
        // test instance's for an alpha or a beta (owner decision, 2026-12-14; ContributionServer.CheckInUrlFor). A property for
        // AppDisplayVersionString's sake, as ContributionServerRootUrl is.
        // Used by: OnlineServices.CheckInVersionAsync
        //
        // CRT.SERVER'S ROUTE SINCE 2026-10-03, not the old check-in address older CRTs post to.
        // CRTs already installed still post there, and Apache forwards it to the same route -
        // CheckInContract keeps the form they have always sent, so both arrive alike.
        public static string CheckInUrl => Handlers.Online.ContributionServer.CheckInUrlFor(AppDisplayVersionString);

        // URL the board views are sent to, by the same rule (ContributionServer.BoardViewsUrlFor).
        // Used by: BoardViewReporter
        public static string BoardViewsUrl => Handlers.Online.ContributionServer.BoardViewsUrlFor(AppDisplayVersionString);

        // How often a running CRT looks whether the server's day has moved on since its last check-in, and checks in again if so -
        // so a CRT left open, or woken from sleep, counts on every day it is in use (owner request, 2026-12-12). A computer woken
        // from sleep checks in within this long of waking: the timer counts only the time it is awake.
        // Used by: OnlineServices.CheckInEachDayWhileRunningAsync
        public static readonly TimeSpan CheckInLooksAgainEvery = TimeSpan.FromMinutes(15);

        // How long either side of midnight in Denmark - the server's day, by this computer's clock, never the computer's own
        // midnight - no look of a running CRT checks in (code review loop, 2026-12-12, rounds 1 to 4): the server counts a check-in
        // on its own day, and a clock some minutes fast sent the first look after midnight while the server was still on the old
        // day - every night - so the installation counted twice on one day and not at all on the next; a slow clock did the same
        // the other way. A clock up to this far off no longer straddles midnight. A launch is not held back by it.
        // Used by: OnlineServices.CheckInIfDueAsync
        public static readonly TimeSpan CheckInLooksKeepFromMidnight = TimeSpan.FromMinutes(30);

        // The LIVE CRT.Server host with NO path. Its "/api" twin below is where every CRT sends its
        // feedback - a pre-release too, so the feedback mail always reaches the live service
        // (2026-10-25). A release's contribution service and usage statistics are this one too; a
        // pre-release sends those to the test instance (ContributionServerRootUrl, CheckInUrl - the
        // usage statistics since 2026-12-14).
        public const string CrtServerRootUrl = "https://classic-repair-toolbox.dk";

        // Base URL of the LIVE CRT.Server API: feedback (TabFeedback.FeedbackUrl), from every CRT.
        //
        // *** IT CARRIES "/api", AND THE ROOT DOES NOT - ON PURPOSE. *** SubmissionClient appends
        // only "/submissions", while the review routes append "/api/review/...". A base ending in
        // "/api" handed to the review client would request "/api/api/..." - a 404 on the first
        // request. ReviewApiRoutesTests pins the review side.
        public const string CrtServerBaseUrl = CrtServerRootUrl + "/api";

        // The website's "Fun facts" page - what the usage statistics are for. Linked from the "About" tab, and from the
        // "Configuration" tab's "Usage statistics" text (owner request, 2026-12-13).
        // Used by: TabAbout, TabConfiguration
        public const string FunFactsPageUrl = "https://classic-repair-toolbox.dk/funfacts/";

        // ###########################################################################################
        // *** THE CONTRIBUTION SERVICE THIS CRT SUBMITS TO, SIGNS IN TO AND ASKS THE API REVISION OF,
        // DECIDED BY ITS VERSION (owner decision, 2026-11-09: "if the <InformationalVersion> is not a
        // 'real' version, then the application will refer to the 'crt-server-test' ... If it is a real
        // version, then it should refer to the 'crt-server'"). *** An alpha or a beta talks to the TEST
        // instance - its own program, database and port (5198) beside the live one (INSTALLING.md, "A
        // test instance for pre-releases"); a release to the live service (5199). The rule is
        // ContributionServer.RootUrlFor - nothing is changed by hand on release day any more (the test
        // instance came 2026-10-25 as a constant, set back to the live service on release day).
        //
        // What a CRT remembers of the service it talks to - the Maintainer tab's sign-in and the
        // receipts of what it sent - is kept in files of the test instance's own while it does
        // (ContributionServer.FileNameFor), never in the ones a release reads and writes.
        //
        // PROPERTIES, not fields: AppDisplayVersionString is declared further down, and a field here
        // would be initialised before it, reading null - every release would talk to the test instance.
        // ###########################################################################################
        public const string TestServerRootUrl = "https://classic-repair-toolbox.dk/crt-test";

        public static string ContributionServerRootUrl => Handlers.Online.ContributionServer.RootUrlFor(AppDisplayVersionString);

        // The same with "/api" - SubmissionClient's base (see CrtServerBaseUrl for why both exist).
        public static string ContributionServerBaseUrl => ContributionServerRootUrl + "/api";

        // Whether this CRT talks to the test instance - its sign-in and submissions screens say so.
        public static bool UsesTestServer => string.Equals(ContributionServerRootUrl, TestServerRootUrl, StringComparison.Ordinal);

        // Timeout for uploading one blob chunk. Generous, because a contributor on a domestic
        // connection uploading a 40 MB board scan is doing nothing wrong - and unlike the manifest
        // fetch, failing here costs real work rather than a retry.
        //
        // Used by: SubmissionClient.UploadBlobAsync
        public static readonly TimeSpan SubmissionUploadTimeout = TimeSpan.FromMinutes(10);

        // Timeout for creating and finalising a submission. NOT ApiTimeout, which they shared until
        // 2026-09-25: both do real work. Create sends the whole manifest - every file and every
        // board row, hundreds of kilobytes for a large board, over the contributor's UPLOAD
        // bandwidth - and the server then copies every file it already has published into its
        // store; finalise re-hashes every file the submission names. For a 1,200-file board that
        // is seconds each, and a create that times out after the server has done its work loses
        // the capability token for good - the submission can never be finished or looked up.
        //
        // Used by: SubmissionClient.CreateAsync, SubmissionClient.FinaliseAsync
        public static readonly TimeSpan SubmissionRequestTimeout = TimeSpan.FromMinutes(2);

        // Board views (CRT.Data's BoardViewContract): how long a report may take - up to 200 short
        // views and the server looking up a country - and how long after a view is counted the
        // waiting views are sent, so changing boards a few times in a row goes as one report - and
        // how often, while CRT is open, views a send could not deliver are tried again.
        // Used by: BoardViewReporter, Main.BoardViews
        public static readonly TimeSpan BoardViewTimeout = TimeSpan.FromSeconds(20);
        public static readonly TimeSpan BoardViewSendDelay = TimeSpan.FromMinutes(1);
        public static readonly TimeSpan BoardViewRetryInterval = TimeSpan.FromMinutes(15);

        // Timeout for genuinely small API calls - a short form POST and its short reply.
        // Used by: OnlineServices.CheckInVersionAsync, SubmissionClient.GetStatusAsync
        public static readonly TimeSpan ApiTimeout = TimeSpan.FromSeconds(5);

        // Timeout for the checksum manifest fetch. This is NOT a lightweight call and must not go
        // back to sharing ApiTimeout: the manifest lists every data file on the server (~11,000
        // entries, ~3.3 MB uncompressed) and is the largest single transfer at startup.
        // HttpClient.Timeout is a total budget covering DNS, connect, TLS and reading the whole
        // body, so the old 5 seconds failed consistently - not intermittently - for every user on
        // less than roughly 5.5 Mbit/s.
        // Used by: OnlineServices.FetchManifestAsync
        public static readonly TimeSpan ManifestTimeout = TimeSpan.FromSeconds(30);

        // How long a data file download may go with NOTHING arriving before it gives up. Not a total
        // budget (code review, 2026-10-13): HttpClient.Timeout is one, and at 30 seconds no file
        // above ~20 MB ever arrived on a slower line - six shipped files are bigger, two KiCad boards
        // 44 MB. A download now takes as long as it takes while bytes keep coming (NoProgressWatchdog).
        // Used by: OnlineServices.DownloadFileAsync
        public static readonly TimeSpan DownloadNoProgressTimeout = TimeSpan.FromSeconds(30);

        // Name of the file holding the SHA-256 of every local data file with the file's stamp, so a
        // launch hashes only what changed (LocalChecksumCache). In CRT's AppData folder, beside "Data".
        // Used by: OnlineServices.SyncFilesAsync
        public const string DataChecksumCacheFileName = "Classic-Repair-Toolbox.data-checksums.json";

        // Timeout for feedback upload requests, which may include large attachments - up to 250 MB
        // packed since 2026-10-03, which five minutes cut off below ~7 Mbit/s. An HOUR is the
        // outer bound only: the "please wait" overlay gives up after two minutes with NO progress
        // (WaitLimit), and the upload reports a percentage as it goes.
        // Used by: TabFeedback.ProcessAndSendFeedbackAsync
        public static readonly TimeSpan UploadTimeout = TimeSpan.FromHours(1);

        // ===== GitHub Updates ======================================================================

        // GitHub repository owner used to check for application updates via Velopack.
        // Used by: UpdateService.CheckForUpdateAsync
        public const string GitHubOwner = "HovKlan-DH";

        // GitHub repository name used to check for application updates via Velopack.
        // Used by: UpdateService.CheckForUpdateAsync
        public const string GitHubRepo = "Classic-Repair-Toolbox";

        // The page listing every release, pre-releases included - and one release's own page.
        // Used by: Main's update banner ("View notes") and the "CRT has to be updated" overlay
        public const string GitHubReleasesUrl = $"https://github.com/{GitHubOwner}/{GitHubRepo}/releases";

        public static string GitHubReleaseUrl(string version) => $"{GitHubReleasesUrl}/tag/{version}";

        // ===== In-app Wiki help links =============================================================

        // The Wiki pages opened by the "?" help buttons in the shipped application. Renaming or
        // deleting one of these pages breaks a button in builds already installed, which no update
        // can fix - so they are named here once rather than as literals at each call site, and
        // WikiHelpPageNamesTests asserts each one still matches a file in Assets/Wiki/.
        // Used by: TabConfiguration, ComponentInfoWindow, BaselineRunWindow, BoardTableEditor
        public const string WikiPageWorkbooks = "Workbooks-tab";
        public const string WikiPageMiniPro = "MiniPro-programmer";
        public const string WikiPageScopeKeyboard = "Controlling-oscilloscope-with-keyboard";
        public const string WikiPageScopeSync = "Synchronize-oscilloscope";
        public const string WikiPageMaintainer = "Maintainer-tab";
        public const string WikiPageViewOnlineSource = "View-boards-from-online-source";

        // The table view's keys and buttons - copy, paste, find and replace (owner request, 2026-11-11: "we need to reference a
        // Wiki, so the user can see what options there is - e.g. how to copy/paste etc.").
        public const string WikiPageTableView = "Table-view";

        // Every value of an oscilloscope model, a section each - "Learn more" beside each value in the "Oscilloscope" tab's model
        // editor opens its section (owner request, 2026-12-04: "I would like a "Learn more" per field on this tab, navigating to Wiki
        // and then have some elaborative information there, instead of having so much text in the UI"; ScopeModelField.WikiAnchor).
        public const string WikiPageOscilloscopeModel = "Oscilloscope-model";

        // What CRT sends home and what is kept of it - "Learn more" beside the "Configuration" tab's "Send anonymous usage statistics" (owner
        // request, 2026-12-12).
        public const string WikiPageInformationCollected = "Information-collected";

        // A section of a Wiki page, by its heading's anchor (WikiAnchors).
        public static string WikiSectionUrl(string pageName, string anchor) => $"{WikiPageUrl(pageName)}#{anchor}";

        // Builds the full URL of a Wiki page from the repository owner/name above, so a repository
        // rename does not have to be chased through five string literals.
        // Used by: TabConfiguration, ComponentInfoWindow
        public static string WikiPageUrl(string pageName) =>
            $"https://github.com/{GitHubOwner}/{GitHubRepo}/wiki/{pageName}";

        // The same page as its Markdown, plain text - what an AI assistant reads most easily (ScopeModelAiRequest).
        public static string WikiPagePlainUrl(string pageName) =>
            $"https://raw.githubusercontent.com/wiki/{GitHubOwner}/{GitHubRepo}/{pageName}.md";

        // ===== Schematics Viewer ==================================================================

        // Zoom multiplier applied per mouse wheel step.
        // Used by: Main.OnSchematicsZoom
        public const double SchematicsZoomFactor = 1.5;

        // Maximum allowed zoom level.
        // Used by: Main.OnSchematicsZoom
        public const double SchematicsMaxZoom = 20.0;

        // Maximum pixel width used when pre-scaling schematic thumbnail images.
        // Used by: SchematicThumbnailSet.Decode (the board load's thumbnails)
        public const int ThumbnailMaxWidth = 800;

        // Logical pixel size of the splash screen window, matching Splash.axaml Width/Height.
        // Used by: App.OnFrameworkInitializationCompleted to center the splash on the saved screen.
        public const int SplashWidth = 600;
        public const int SplashHeight = 350;

        // How long the splash waits for the first board to be drawn before the window is shown anyway, the board coming
        // in as it is read (owner report, 2026-11-09: the window stood empty for a couple of seconds - Main.FirstBoard.cs).
        // A board read from a slow disk or a first launch's thousands of pictures must not keep CRT hidden for long.
        // Used by: App.StartApplicationAsync
        public static readonly TimeSpan SplashWaitsForFirstBoardAtMost = TimeSpan.FromSeconds(10);

        // ###########################################################################################
        // Numeric application version used for version comparisons against versioned data files.
        // ###########################################################################################
        public static readonly string AppNumericVersionString = GetNumericAppVersion();

        // ###########################################################################################
        // Human-readable application version shown in UI and logs.
        // Prefers InformationalVersion and strips SemVer build metadata.
        // ###########################################################################################
        public static readonly string AppDisplayVersionString = GetDisplayAppVersion();

        // ###########################################################################################
        // Builds the numeric application version from the executing assembly version metadata.
        // Includes the revision component only when it is explicitly greater than zero.
        // ###########################################################################################
        private static string GetNumericAppVersion()
        {
            var version = Assembly.GetExecutingAssembly().GetName().Version;

            if (version == null)
            {
                return "0.0.0";
            }

            return version.Revision > 0
                ? $"{version.Major}.{version.Minor}.{version.Build}.{version.Revision}"
                : $"{version.Major}.{version.Minor}.{version.Build}";
        }

        // ###########################################################################################
        // Builds the display version from the executing assembly informational metadata.
        // Falls back to the numeric version when no informational version is available.
        // ###########################################################################################
        private static string GetDisplayAppVersion()
        {
            var assembly = Assembly.GetExecutingAssembly();

            var informationalVersion = assembly
                .GetCustomAttribute<AssemblyInformationalVersionAttribute>()
                ?.InformationalVersion;

            if (!string.IsNullOrWhiteSpace(informationalVersion))
            {
                var plusIndex = informationalVersion.IndexOf('+');
                return plusIndex >= 0
                    ? informationalVersion.Substring(0, plusIndex)
                    : informationalVersion;
            }

            return GetNumericAppVersion();
        }

        // ###########################################################################################
        // Returns true when the application was compiled as a DEBUG build.
        // RELEASE builds always report false here.
        //
        // This is reported in the log and nothing else. No application behaviour may depend on it —
        // anything that should differ between a normal run and a development run belongs in
        // SimulationOptions as a command-line switch, so both builds can reach it.
        // ###########################################################################################
        public static bool IsDebugBuild
        {
            get
            {
#if DEBUG
                return true;
#else
                return false;
#endif
            }
        }

        // ###########################################################################################
        // Returns the effective checksum manifest URL for the current build and user setting.
        // ###########################################################################################
        public static string GetChecksumsUrl()
        {
            return UserSettings.DownloadDataFromTestSource
                ? ChecksumsUrl_test
                : ChecksumsUrl;
        }

        // ###########################################################################################
        // THE NAME OF THE DATA SOURCE CRT IS DOWNLOADING FROM, for status text and banners.
        //
        // *** THE TWO SOURCES ARE "the stable source" AND "the BETA source" (owner decision,
        // 2026-10-01). *** They had no names a user could tell apart: the ordinary one was "online
        // source" - which the BETA one also is - so nothing in the app said what the choice
        // actually was. "Production" is the word the server, the Maintainer tab and the deployment
        // notes use, and it stays there, but it is an industry term for the live machine: a hobby
        // repairer reads it as manufacturing, not as "tested and released to everybody". "Stable"
        // says the thing that matters when picking, and it pairs with BETA the way firmware
        // downloads already do everywhere else.
        //
        // Change this in step with the Wiki and the Maintainer tab's own wording - a source called
        // two different things in two windows is the problem this naming was asked to fix.
        // ###########################################################################################
        public static string GetOnlineSourceLabel()
        {
            return UserSettings.DownloadDataFromTestSource
                ? "BETA source"
                : "stable source";
        }

    }

    public partial class App : Application
    {
        // ###########################################################################################
        // Once, before any control exists: every tooltip opens at its control's edge, never under
        // the pointer, where it took clicks (2026-09-30) - see ToolTipPlacement. Static, so the
        // headless tests' App subclass - whose startup is deliberately empty - has it too.
        // ###########################################################################################
        static App()
        {
            Handlers.Theming.ToolTipPlacement.UseControlEdgePlacement();
            ColorPickerDropper.UseInEveryColorPicker();

            // The table's "Learn more" opens its Wiki page as every help button does - a shared control logs nothing itself.
            BoardTableEditor.OpensWikiPage = page => ExternalTargetLauncher.OpenOrSay(AppConfig.WikiPageUrl(page));
        }

        // ###########################################################################################
        // Loads the Avalonia XAML resources for the application instance.
        // ###########################################################################################
        public override void Initialize()
        {
            AvaloniaXamlLoader.Load(this);

            // Shift+Delete cuts in every text box (owner report, 2026-11-07) - see TextEditingKeys. Here, not in the
            // static constructor: the platform's keys exist once the platform is set up, before Initialize.
            Handlers.Theming.TextEditingKeys.UseShiftDeleteCut(this.PlatformSettings?.HotkeyConfiguration);
        }

        // ###########################################################################################
        // "About Classic Repair Toolbox" in macOS's app menu (App.axaml): CRT's "About" tab, once CRT's window is shown. It is the
        // main window from before the splash's wait for the first board, so Main.ShowAboutFromAppMenu asks whether it is shown.
        // ###########################################################################################
        private void OnAboutMenuItemClick(object? sender, EventArgs e)
        {
            if (this.ApplicationLifetime is IClassicDesktopStyleApplicationLifetime { MainWindow: Main main })
            {
                main.ShowAboutFromAppMenu();
            }
        }

        // ###########################################################################################
        // Applies the persisted theme: light or dark, nothing else (owner request, 2026-11-17: "I want to remove the "User
        // preference" option, and only support light and dark themes" - its colors, typed into the settings file, went with
        // it). A "UserPreference" an earlier CRT stored reads as the light theme it was drawn over (UserSettings.ThemeVariant).
        // ###########################################################################################
        public void ApplyConfiguredTheme()
        {
            this.RequestedThemeVariant = UserSettings.ThemeVariant == "Dark"
                ? Avalonia.Styling.ThemeVariant.Dark
                : Avalonia.Styling.ThemeVariant.Light;
        }

        // ###########################################################################################
        // Registers global exception handlers so that ANY unexpected crash reaches the log and the
        // crash file, rather than the application simply vanishing from the user's screen.
        //
        // There are four distinct ways this application can die, and they need four handlers - a
        // crash caught by one is invisible to the others. Two of them were previously unhandled,
        // which is why crashes were being seen with nothing written anywhere:
        //
        //   Dispatcher          - an exception thrown inside a UI event handler, a binding, or a
        //                         layout/render pass on the UI thread. This is BY FAR the most
        //                         likely source in this application (every tab's logic runs here)
        //                         and it was NOT handled before, so those crashes were silent.
        //   Task scheduler      - a faulted Task that nobody awaited. Note this only fires when the
        //                         Task is FINALISED, so it is inherently late and may never arrive
        //                         at all; it is a backstop, not a primary net.
        //   AppDomain           - anything else that reaches the top of a thread, including the
        //                         render thread. The process is already dying by this point.
        //   Startup             - see OnFrameworkInitializationCompleted, which is "async void" and
        //                         so has no caller able to observe a throw.
        //
        // WHY THE DISPATCHER HANDLER DOES NOT SWALLOW THE EXCEPTION: setting "Handled = true" would
        // keep the window alive after an arbitrary failure, leaving the user with a UI in an
        // unknown, half-updated state that quietly corrupts their worklog data on the next save.
        // The report is written and the crash is then allowed to proceed exactly as it did before,
        // so this changes what is RECORDED, never what the application does.
        // ###########################################################################################
        private static void SetupGlobalExceptionLogging()
        {
            CrashLogger.Initialize(AppConfig.AppDisplayVersionString);

            // The UI thread. This is the handler that was missing, and it is the one that matters
            // most: an exception in any click handler, template, binding or layout pass lands here.
            //
            // Written as "Dispatcher.UIThread" EXPLICITLY. Both of these events are INSTANCE members
            // of a Dispatcher, and "Application" happens to inherit a "Dispatcher" property - so a
            // bare "Dispatcher.UnhandledException" inside this class silently binds to
            // "this.Dispatcher" rather than to the type, which reads like a static subscription
            // while being anything but. Naming the UI dispatcher outright says which one is meant.
            //
            // The FILTER runs first and while the stack is still intact - before the dispatcher has
            // unwound it - so it is the place a full stack trace is most reliably available.
            // "RequestCatch" is deliberately left untouched: changing it would alter whether the
            // exception is caught, and this handler only observes.
            //
            // Every handler ends with Logger.Flush: the log is written in batches (Logger), and the
            // lines just before a crash are the ones that explain it. CrashLogger's report is a
            // Critical line, written at once anyway; the flush is for everything that led up to it.
            //
            // The settings waiting to be written go out too (UserSettings.Flush, 2026-11-16) wherever the
            // crash is fatal: they are written a moment after they change, and a crash in between lost them.
            Dispatcher.UIThread.UnhandledExceptionFilter += (s, e) =>
            {
                CrashLogger.Log("Dispatcher (UI thread)", e.Exception, isFatal: true);
                UserSettings.Flush();
                Logger.Flush();
            };

            // Also subscribed, because the filter does not run in every path that ends here - a
            // miss is far more expensive than a duplicate. The duplicate itself is no longer
            // written out in full: CrashLogger recognises the same exception instance arriving from
            // a second handler and records it as one "[Also seen by: ...]" line under the report it
            // already wrote, so one fault reads as one report while every handler keeps its cover.
            Dispatcher.UIThread.UnhandledException += (s, e) =>
            {
                CrashLogger.Log("Dispatcher (UI thread, unhandled)", e.Exception, isFatal: true);
                UserSettings.Flush();
                Logger.Flush();

                // Deliberately NOT setting "e.Handled = true" - see the note above.
            };

            AppDomain.CurrentDomain.UnhandledException += (s, e) =>
            {
                var exception = e.ExceptionObject as Exception;

                // "IsTerminating" is false only in rare hosted cases; it is reported rather than
                // assumed, because whether the process survived is the first thing to know when
                // reading a report against a user's description of what they saw.
                CrashLogger.Log(
                    $"AppDomain (terminating: {e.IsTerminating})",
                    exception,
                    isFatal: e.IsTerminating);

                if (exception == null)
                {
                    // A non-Exception throw. Previously this branch logged nothing whatsoever.
                    Logger.Critical($"Unhandled non-Exception object thrown: [{e.ExceptionObject}]");
                }

                if (e.IsTerminating)
                {
                    UserSettings.Flush();
                }

                Logger.Flush();
            };

            TaskScheduler.UnobservedTaskException += (s, e) =>
            {
                CrashLogger.Log("Unobserved Task", e.Exception, isFatal: false);
                Logger.Flush();

                // Observing it keeps the previous behaviour: an unawaited background failure has
                // never been allowed to take the application down, and that is still right - the
                // difference is that it is now recorded in full rather than as one log line.
                e.SetObserved();
            };
        }

        // ###########################################################################################
        // Shows the splash screen, initializes data (syncing with online source), then opens the main window.
        // ###########################################################################################
        public override async void OnFrameworkInitializationCompleted()
        {
            // Logging and the crash handlers come FIRST, before anything that could throw, so that
            // a failure in startup itself is still recorded.
            Logger.Initialize();
            // Installs the CRT.Data logging seam (see CrtLog's header comment) right after the log
            // file itself becomes writable, so a class moved into CRT.Data (BoardDataReader and
            // friends) logs to this same file from its very first call.
            CrtLog.Sink = new AppLoggerAdapter();
            SetupGlobalExceptionLogging();

            // This method is "async void", which Avalonia requires here but which has a sharp edge:
            // there is no caller able to observe a throw, so an exception after the first "await"
            // is lost entirely - the splash would simply sit on screen, or the window would never
            // appear, with nothing written down. A crash during startup is also the WORST one to
            // lose, since the user cannot reach the Configuration tab to send their log.
            //
            // TaskScheduler.UnobservedTaskException does not cover this: there is no Task for it to
            // finalise. So the whole body is wrapped explicitly.
            try
            {
                await this.StartApplicationAsync();
            }
            catch (Exception ex)
            {
                CrashLogger.Log("Application startup", ex, isFatal: true);
                Logger.Flush();

                // Rethrowing here would only reach the same "async void" void, so instead the
                // failure is surfaced the one way that still works this early: shut down with a
                // non-zero exit code, having already written the report to disk.
                try
                {
                    if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime failedLifetime)
                    {
                        failedLifetime.Shutdown(1);
                    }
                }
                catch (Exception shutdownFailure)
                {
                    Logger.Critical($"Shutdown after startup failure also failed: {shutdownFailure}");
                }
            }
        }

        // ###########################################################################################
        // The real startup sequence: splash, data initialisation, then the main window.
        //
        // Split out of OnFrameworkInitializationCompleted purely so that method can wrap it in a
        // try/catch - see the note there about "async void" losing exceptions.
        // ###########################################################################################
        private async Task StartApplicationAsync()
        {

            // QuestPDF (the workbook PDF export) REQUIRES a licence type to be declared before it
            // generates anything, and throws on the first export if it is not - so it is set here,
            // at startup, rather than at the export call site where a missing line would only be
            // discovered by a user trying to export. The same call sets the font settings the
            // export depends on; see ConfigureQuestPdf for the licence and for why each is set.
            WorkbookPdfExporter.ConfigureQuestPdf();

            // The build configuration goes on this line because startup timings are meaningless
            // without it: DEBUG builds are JIT-only, and ReadyToRun applies only to a RID-targeted
            // publish - so a timing from the wrong build is worse than none. It says nothing about
            // application behaviour, which is identical in both builds.
            Logger.Info($"Classic Repair Toolbox version [{AppConfig.AppDisplayVersionString}] [{(AppConfig.IsDebugBuild ? "DEBUG" : "RELEASE")} build] launched");


            // Startup timing. The first milestone covers everything that happened before the log
            // file even existed - Velopack, the Avalonia AppBuilder, platform detection and parsing
            // App.axaml - which is exactly the stretch where nothing is on screen yet.
            var processStartTime = StartupTimeline.TryResolveProcessStartTime();
            var startupTimeline = new StartupTimeline(processStartTime ?? DateTime.Now);

            if (processStartTime == null)
            {
                Logger.Warning("Process start time unavailable - startup milestones are measured from the first log line, not from process start");
            }

            Logger.Info(startupTimeline.Record("Runtime and UI framework ready", DateTime.Now));

            UserSettings.Load();

            // The separate maintainer application's "Show changes only", carried into CRT's own
            // settings once and its file removed (2026-09-29: it became the Maintainer tab). Right
            // after the settings load, so the value lands in the settings just read. "On" is the
            // same rows the table's colour-key filter shows for BoardTableRowFilter.Changes.
            MaintainerSettingsMigration.Apply(
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), AppConfig.AppFolderName),
                value => UserSettings.MaintainerTableFilter = value ? BoardTableRowFilter.Changes : BoardTableRowKinds.None);

            // Loaded unconditionally here, NOT inside the desktop-lifetime branch below. Every
            // WorklogManager read returns empty until this has run, and CreateWorkbook refuses with
            // "no usable workbook root folder", so a lifetime other than the classic desktop one
            // would leave the whole worklog feature silently inert.
            //
            // It reads "--workbooks-root=" the same way DataManager reads "--data-root=", and takes
            // the arguments from the process rather than from desktop.Args precisely so it does not
            // have to wait for that branch. Element 0 is the executable path, which is why it is
            // skipped - it is not an argument, and passing it in would have the resolver test a
            // file path against the switch prefix.
            WorklogManager.Load(Environment.GetCommandLineArgs().Skip(1).ToArray());

            // Same reasoning as WorklogManager.Load immediately above: unconditional, read from the
            // raw process args rather than desktop.Args, so DataManager.LoadBoardDataAsync can
            // resolve a draft for the very first board load. "--drafts-root=" follows the same
            // parsing convention as "--data-root="/"--workbooks-root=".
            DraftManager.Load(Environment.GetCommandLineArgs().Skip(1).ToArray());

            // The traces drawn on schematics - before the first board load reads them (and before a
            // schematic rename can move them). It loaded itself the first time it was touched; a
            // headless test touching it read the user's real file.
            TraceStorage.Load();

            // Submission receipts - what this computer has sent, so the "my submissions" view can
            // ask the server how each one is getting on. Unconditional and cheap (one small JSON
            // file), and it takes no command-line override: unlike the data, workbooks and drafts
            // roots, this is not a tree anyone browses by hand, and it carries capability tokens
            // that have no business being pointed at an arbitrary folder.
            SubmissionReceiptStore.Load();

            // The Maintainer tab's remembered sign-in (DPAPI-protected on Windows, never stored
            // elsewhere). Only the file's place is resolved here; the tab reads it the first time it
            // is shown. Beside the receipts: one small file in the same folder.
            ReviewSessionStore.Initialise();

            // Board views waiting to be sent (Main.BoardViews.cs) - loaded before the first board is,
            // since that board is counted too. One small JSON file, like the receipts above.
            BoardViewReporter.Load();

            // Loud on purpose. A simulated update looks exactly like a real one in a screenshot, so
            // the log has to be the place where that is unambiguous when a bug report arrives.
            //
            // This sits after UserSettings.Load() rather than up beside the version line because it
            // reports whether the launch version check is enabled, and before the load that setting
            // would read as its default instead of the user's actual value.
            if (SimulationOptions.Current.IsAnyActive)
            {
                Logger.Warning("Simulation mode active:");

                foreach (var line in SimulationOptions.Current.DescribeForLog(UserSettings.CheckVersionOnLaunch))
                {
                    Logger.Warning($"    {line}");
                }
            }

            // Apply selected theme early
            this.ApplyConfiguredTheme();

            if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
            {
                var splash = new Splash();

                // Place the splash on the same screen the main window will open on
                if (UserSettings.HasWindowPlacement)
                {
                    double scaling = UserSettings.WindowScreenScaling;
                    var centerX = UserSettings.WindowScreenX + UserSettings.WindowScreenWidth / 2;
                    var centerY = UserSettings.WindowScreenY + UserSettings.WindowScreenHeight / 2;
                    splash.WindowStartupLocation = WindowStartupLocation.Manual;
                    splash.Position = new PixelPoint(
                        centerX - (int)(AppConfig.SplashWidth * scaling / 2),
                        centerY - (int)(AppConfig.SplashHeight * scaling / 2));
                }

                desktop.MainWindow = splash;

                // Create a TaskCompletionSource to bridge the event into an awaitable task
                var splashOpened = new TaskCompletionSource();
                splash.Opened += (s, e) => splashOpened.TrySetResult();

                splash.Show();

                // Wait until Avalonia explicitly fires the "opened" event, guaranteeing the UI is visibly drawn
                await splashOpened.Task;

                Logger.Info(startupTimeline.Record("Splash visible", DateTime.Now));

                // Either use local data or sync it from online source
                await DataManager.InitializeAsync(desktop.Args ?? []);

                Logger.Info(startupTimeline.Record("Data initialised", DateTime.Now));

                var main = new Main();
                desktop.MainWindow = main;

                Logger.Info(startupTimeline.Record("Main window built", DateTime.Now));

                // The window's outward-facing startup - the hardware/board data it reads from
                // DataManager, the update check and the background data sync. These used to run from
                // Main's constructor; they live in StartAsync so the window can be constructed
                // without touching the network or DataManager's statics (see StartAsync's comment).
                //
                // BEFORE Show(), because that is where the constructor did this work: the combos and
                // the first board load have to be in place before the window is first painted, or
                // the user sees an empty dropdown and an empty component list until the load
                // finishes, and Main's own Opened handler runs ahead of the load instead of after
                // it. StartAsync's synchronous head (PopulateHardwareDropDown, which cascades into
                // the whole first board load) therefore still completes before Show(), exactly as it
                // did from the constructor.
                //
                // Deliberately not awaited: everything after that head is long-running background
                // work, and the constructor never blocked on it either. Awaiting here would hold the
                // splash open for the whole data sync and change what "Main window shown" means in
                // the timeline logged below. StartAsync catches and logs its own exceptions, since
                // discarding the Task means nothing else observes them.
                _ = main.StartAsync();

                // ###########################################################################################
                // *** THE SPLASH STAYS UNTIL THE FIRST BOARD IS DRAWN (owner report, 2026-11-09: "It can take
                // a couple of seconds before it will populate the schematic image and thumbnails etc. and in
                // the meantime I see an empty UI"). *** The board load is asynchronous - its file read, its
                // thumbnails decoded and its picture read off the UI thread - so a window shown at once was
                // painted before any of it. It is shown once the first board is in (Main.FirstBoard.cs), or
                // after AppConfig.SplashWaitsForFirstBoardAtMost, whichever comes first.
                // ###########################################################################################
                splash.ShowStatus("Opening the board");

                bool firstBoardDrawn = await main.WaitForFirstBoardAsync(AppConfig.SplashWaitsForFirstBoardAtMost);

                Logger.Info(firstBoardDrawn
                    ? startupTimeline.Record("First board drawn", DateTime.Now)
                    : $"The first board was not drawn within [{AppConfig.SplashWaitsForFirstBoardAtMost.TotalSeconds:0}] seconds - the window is shown, the board coming in as it is read");

                main.Show();
                splash.Close();

                Logger.Info(startupTimeline.Record("Main window shown", DateTime.Now));
                Logger.Info("Application UI opened");

                // UI has finished loading, so we can do a check-in - and again on each later day CRT is left open
                _ = OnlineServices.CheckInVersionAsync();
                _ = OnlineServices.CheckInEachDayWhileRunningAsync();

                // ...and send the board views an earlier run could not (no network, or closed
                // before its send). Never throws; nothing waits on it.
                _ = BoardViewReporter.SendWaitingAsync();
            }

            base.OnFrameworkInitializationCompleted();
        }


    }


}