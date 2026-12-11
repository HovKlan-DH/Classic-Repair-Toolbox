using Avalonia.Controls;
using CRT;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// INSTALLING AN UPDATE AND "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" (Main.Updates.cs). Main's StartAsync is never called
// (MainWindowTests' header).
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class MainInstallUpdateTests : IDisposable
{
    private const string BoardKey = "Commodore 64|250407";
    private const string DraftedBoard = "Commodore/C64/250407/board.json";

    private readonly TempWorkspace thisWorkspace = new();

    public MainInstallUpdateTests()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbook"));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings.json", "{}"));
        DraftManager.LoadFrom(this.thisWorkspace.Path_("Drafts"));
    }

    public void Dispose()
    {
        DraftManager.LoadFrom(string.Empty);
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbook-after"));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings-after.json", "{}"));
        this.thisWorkspace.Dispose();
    }

    private static BoardData Board() => new()
    {
        Components = [new ComponentEntry { BoardLabel = "U8", Category = "IC", FriendlyName = "CPU", Package = "DIP-40" }],
        ComponentImages = [new ComponentImageEntry { BoardLabel = "U8", Pin = "1", Name = "VSS", File = "Scope baseline/b.png" }],
        ComponentPins = [new ComponentPinEntry { BoardLabel = "U8", Pin = "1", Name = "VSS" }],
    };

    // CRT's window on the board's draft, as Main reads it.
    private static CRT.Main WindowOnItsDraft(BoardData board)
    {
        string boardFile = DraftFolderLayout.GetWorkbookPath(DraftManager.DraftsRoot, DraftedBoard);
        Directory.CreateDirectory(Path.GetDirectoryName(boardFile)!);
        CachedWorkbooks.Write(boardFile, board);
        DraftMarkerStore.Save(DraftFolderLayout.GetMarkerPath(DraftManager.DraftsRoot, DraftedBoard), new DraftMarker { BoardKey = DraftedBoard });

        var entry = new HardwareBoardEntry { HardwareName = "Commodore 64", BoardName = "250407", ExcelDataFile = DraftedBoard };
        var window = new CRT.Main { BoardKeyOverrideForTests = BoardKey, Width = 1300, Height = 800 };

        window.TabDrafts.HardwareBoardsOverrideForTests = [entry];
        window.TabDrafts.PublishedBoardOverrideForTests = _ => null;
        window.TabDrafts.RefreshDrafts();
        window.UseBoardForTests(entry, board);

        return window;
    }

    // ###########################################################################################
    // *** INSTALLING AN UPDATE CLOSES "CAPTURE FROM OSCILLOSCOPE PIN-BY-PIN" BEFORE ITS DOWNLOAD (code review, 2026-12-11). *** Asked
    // only before it, a capture taken under the download - the window's keys being outside its wait - waited to be set as a baseline,
    // and the restart threw it away unasked. Nothing waits in it as the download begins, so nothing is lost closing it.
    // ###########################################################################################
    [Fact]
    public async Task Installing_an_update_closes_the_capture_window_before_the_download()
    {
        await UiTest.RunAsync(async () =>
        {
            CRT.Main window = WindowOnItsDraft(Board());
            window.TabDrafts.UseScope(new FakeBaselineScope(), connected: true);
            var popup = new Window { Width = 400, Height = 300 };
            popup.Show();

            var shown = new ComponentImageEntry { BoardLabel = "U8", Pin = "1", Name = "VSS", File = "Scope baseline/b.png" };
            Assert.Equal(TabDrafts.BaselineCaptureOpening.Opened, await window.TabDrafts.CaptureBaselineAsync("U8", string.Empty, shown, popup, null));
            BaselineCaptureWindow capture = window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests!;
            Assert.False(capture.IsClosedForTests);

            bool? openUnderTheDownload = null;
            window.DownloadAndInstallOverrideForTests = _ =>
            {
                openUnderTheDownload = !capture.IsClosedForTests;
                return Task.FromResult(false);
            };

            await window.InstallPendingUpdateAsync();

            Assert.False(openUnderTheDownload);
            Assert.Null(window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests);

            popup.Close();
            window.Close();
        });
    }

    // ###########################################################################################
    // *** "CAPTURE NEW BASELINE" ON A COMPONENT INFO WINDOW OPENS NOTHING WHILE AN UPDATE DOWNLOADS (a fourth code review, 2026-12-11).
    // *** The popup is a window of its own, which the download's wait does not cover: it opened the virtual oscilloscope again, and what
    // was captured there the restart threw away unasked.
    // ###########################################################################################
    [Fact]
    public async Task Capture_new_baseline_on_a_popup_opens_nothing_while_an_update_downloads()
    {
        await UiTest.RunAsync(async () =>
        {
            CRT.Main window = WindowOnItsDraft(Board());
            window.TabDrafts.UseScope(new FakeBaselineScope(), connected: true);
            var popup = new ComponentInfoWindow { Width = 500, Height = 400 };
            popup.Show();
            var shown = new ComponentImageEntry { BoardLabel = "U8", Pin = "1", Name = "VSS", File = "Scope baseline/b.png" };

            // As ever, it opens the virtual oscilloscope ...
            await window.CaptureBaselineAsync("U8", shown, popup);
            BaselineCaptureWindow opened = window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests!;
            Assert.NotNull(opened);
            opened.LetGo();

            // ... but not while the update downloads.
            BaselineCaptureWindow? openedUnderTheDownload = null;
            window.DownloadAndInstallOverrideForTests = async _ =>
            {
                await window.CaptureBaselineAsync("U8", shown, popup);
                openedUnderTheDownload = window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests;
                return false;
            };

            await window.InstallPendingUpdateAsync();

            Assert.Null(openedUnderTheDownload);

            // Once it is over - here a download that failed - it opens again.
            await window.CaptureBaselineAsync("U8", shown, popup);
            Assert.NotNull(window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests);
            window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests!.LetGo();

            popup.Close();
            window.Close();
        });
    }

    // ###########################################################################################
    // *** ... AND "CAPTURE INTO COLLECTION" NEITHER (code review loop, 2026-12-11). *** What a popup collects into says, while the
    // update downloads, that the virtual oscilloscope may not open - "Capture into collection" asks it (ComponentInfoWindowCollectionsTests).
    // ###########################################################################################
    [Fact]
    public async Task A_popups_collections_refuse_the_virtual_oscilloscope_while_an_update_downloads()
    {
        await UiTest.RunAsync(async () =>
        {
            CRT.Main window = WindowOnItsDraft(Board());
            var entry = new HardwareBoardEntry { HardwareName = "Commodore 64", BoardName = "250407", ExcelDataFile = DraftedBoard };
            Func<bool> refuses = window.CollectionContextFor(entry, []).RefusesVirtualScope!;
            Assert.False(refuses());

            bool? refusedUnderTheDownload = null;
            window.DownloadAndInstallOverrideForTests = _ =>
            {
                refusedUnderTheDownload = refuses();
                return Task.FromResult(false);
            };

            await window.InstallPendingUpdateAsync();

            Assert.True(refusedUnderTheDownload);
            Assert.False(refuses());

            window.Close();
        });
    }

    // ###########################################################################################
    // *** A CAPTURE TAKEN WHILE THE DRAFTS ARE SAVED FOR AN INSTALL IS ASKED ABOUT, AND NOTHING INSTALLED (a third code review,
    // 2026-12-11). *** Asked about only before the drafts were saved, a capture a round took meanwhile - the save's wait does not cover
    // that window - was thrown away unasked as the window closed for the download.
    // ###########################################################################################
    [Fact]
    public async Task A_capture_taken_while_the_drafts_are_saved_is_asked_about_and_nothing_is_installed()
    {
        await UiTest.RunAsync(async () =>
        {
            CRT.Main window = WindowOnItsDraft(Board());
            window.TabDrafts.UseScope(new FakeBaselineScope(), connected: true);
            var popup = new Window { Width = 400, Height = 300 };
            popup.Show();

            var shown = new ComponentImageEntry { BoardLabel = "U8", Pin = "1", Name = "VSS", File = "Scope baseline/b.png" };
            Assert.Equal(TabDrafts.BaselineCaptureOpening.Opened, await window.TabDrafts.CaptureBaselineAsync("U8", string.Empty, shown, popup, null));
            BaselineCaptureWindow capture = window.TabDrafts.ComponentPaneForTests.CaptureWindowForTests!;
            int asked = 0;
            capture.AskAboutWaitingForTests = _ =>
            {
                asked++;
                return Task.FromResult(CapturesWaitingChoice.Cancel);
            };

            window.AfterLeavingConfirmedForTests = async () => Assert.True(await capture.CaptureCurrentAsync());
            bool downloaded = false;
            window.DownloadAndInstallOverrideForTests = _ =>
            {
                downloaded = true;
                return Task.FromResult(false);
            };

            await window.InstallPendingUpdateAsync();
            await capture.AskingForTests;

            Assert.False(downloaded);
            Assert.Equal(1, asked);
            Assert.False(capture.IsClosedForTests);
            Assert.Equal(1, capture.WaitingForTests);

            capture.LetGo();
            popup.Close();
            window.Close();
        });
    }
}
