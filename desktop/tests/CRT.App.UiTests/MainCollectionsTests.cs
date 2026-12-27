using System.Reflection;
using Avalonia.Controls;
using Avalonia.Threading;
using CRT;
using Handlers.Collections;
using Handlers.DataHandling;

namespace ClassicRepairToolbox.Tests.Ui;

// ###########################################################################################
// Main's side of the oscilloscope collections (Main.Collections.cs): what a collection's window asks of CRT's window.
// Main's StartAsync is never called; the board shown is BoardKeyOverrideForTests.
// ###########################################################################################
[Collection("HeadlessUi")]
public sealed class MainCollectionsTests : IDisposable
{
    private const string BoardKey = "Commodore 64|250407";

    private const BindingFlags Any = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;

    private readonly TempWorkspace thisWorkspace = new();

    public MainCollectionsTests()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbooks"));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings.json", "{}"));
        UserSettings.EnableWorklog = true;
    }

    public void Dispose()
    {
        WorklogManager.LoadFrom(this.thisWorkspace.Path_("Workbooks-after"));
        UserSettings.LoadFrom(this.thisWorkspace.WriteFile("settings-after.json", "{}"));
        this.thisWorkspace.Dispose();
    }

    // ###########################################################################################
    // *** A NEW WORKLOG FROM A COLLECTION IS MODAL TO CRT'S WINDOW (code review, 2026-12-07). *** The editor is handed the
    // Schematics tab's schematic image as it is shown, and PictureReads disposes a picture once it is neither shown nor
    // among the last three read. Opened over the collection's window - itself beside CRT's, never modal - the editor left
    // CRT's window usable: three other schematic images clicked there disposed the picture the editor drew, and the render
    // thread took CRT down with the worklog being typed. Its two other ways in were always modal to CRT's window.
    // ###########################################################################################
    [Fact]
    public async Task A_new_worklog_from_a_collection_window_is_modal_to_the_main_window()
    {
        await UiTest.RunAsync(async () =>
        {
            var made = new DateTimeOffset(2026, 12, 7, 8, 0, 0, TimeSpan.Zero);
            var store = new CollectionStore(this.thisWorkspace.Path_("collections"));
            LocalCollection collection = store.Create("Commodore 64", "250407", "PAL", "Black screen", made)!;
            collection = store.AddCapture(
                collection.LocalId,
                CRT.Data.Tests.TestPng.Rgb(16, 10),
                new LocalCapture { ComponentLabel = "U7", Pin = "12", CapturedUtc = made }).Collection!;

            WorklogManager.CreateWorkbook(BoardKey, "No video", string.Empty, null);

            var main = new CRT.Main { BoardKeyOverrideForTests = BoardKey };
            typeof(CRT.Main).GetField("thisCollections", Any)!.SetValue(main, store);
            main.Show();

            // The collection's window: shown beside CRT's, as Main.OpenCollectionWindow shows it.
            var collectionWindow = new Window();
            collectionWindow.Show(main);

            var attaching = (Task<string?>)typeof(CRT.Main)
                .GetMethod("AttachCollectionToWorklogAsync", Any)!
                .Invoke(main, [collection, collectionWindow])!;
            Dispatcher.UIThread.RunJobs();

            // "Create new worklog" picked in the dialog - an entry of none.
            collectionWindow.OwnedWindows.OfType<WorklogAttachCaptureWindow>().Single()
                .Close(new WorklogAttachCaptureWindow.AttachResult(null));
            Dispatcher.UIThread.RunJobs();

            WorklogEntryEditorWindow editor = Assert.Single(main.OwnedWindows.OfType<WorklogEntryEditorWindow>());
            Assert.Empty(collectionWindow.OwnedWindows.OfType<WorklogEntryEditorWindow>());

            // Closed without the "discard?" question a new worklog with photos asks.
            typeof(WorklogEntryEditorWindow).GetField("thisIsClosingConfirmed", Any)!.SetValue(editor, true);
            editor.Close();
            await attaching;

            collectionWindow.Close();
        });
    }

    // ###########################################################################################
    // *** AN UPDATE'S RESTART KEEPS WHAT IS TYPED IN A COLLECTION'S WINDOW (code review, 2026-12-07). *** The window keeps a box
    // as it is left or the window closes; the restart exits with no Closing event, so the title being typed was lost.
    // ###########################################################################################
    [Fact]
    public async Task An_update_s_restart_keeps_what_is_typed_in_a_collection_window()
    {
        await UiTest.RunAsync(async () =>
        {
            var made = new DateTimeOffset(2026, 12, 7, 8, 0, 0, TimeSpan.Zero);
            var store = new CollectionStore(this.thisWorkspace.Path_("collections"));
            LocalCollection collection = store.Create("Commodore 64", "250407", "PAL", "Black screen", made)!;

            var main = new CRT.Main { BoardKeyOverrideForTests = BoardKey };
            typeof(CRT.Main).GetField("thisCollections", Any)!.SetValue(main, store);
            main.Show();

            try
            {
                main.OpenCollectionWindow(collection.LocalId);
                Dispatcher.UIThread.RunJobs();

                CollectionWindow window = Assert.Single(main.OwnedWindows.OfType<CollectionWindow>());
                TextBox title = window.GetControl<TextBox>("TitleBox");
                title.Focus();
                title.Text = "Black screen after the RAM swap";
                Dispatcher.UIThread.RunJobs();

                main.DownloadAndInstallOverrideForTests = async beforeRestart =>
                {
                    await beforeRestart();
                    return false;
                };

                await main.InstallPendingUpdateAsync();

                Assert.Equal("Black screen after the RAM swap", store.Find(collection.LocalId)!.Title);
            }
            finally
            {
                main.IsApplicationShuttingDownForTests = true;
                main.Close();
            }
        });
    }

    // ###########################################################################################
    // *** NOT INTO A WORKLOG OPEN IN ITS EDITOR (code review, 2026-12-07). *** The editor holds the worklog as it read it and writes
    // it back whole - a comment added, Save - so the photos and the link a collection put into that worklog meanwhile were dropped
    // from it, their files left behind. The collection's window is beside CRT's, so it can be used while the editor is open.
    // ###########################################################################################
    [Fact]
    public async Task A_collection_is_not_attached_to_a_worklog_open_in_its_editor()
    {
        await UiTest.RunAsync(async () =>
        {
            var made = new DateTimeOffset(2026, 12, 7, 8, 0, 0, TimeSpan.Zero);
            var store = new CollectionStore(this.thisWorkspace.Path_("collections"));
            LocalCollection collection = store.Create("Commodore 64", "250407", "PAL", "Black screen", made)!;
            collection = store.AddCapture(
                collection.LocalId,
                CRT.Data.Tests.TestPng.Rgb(16, 10),
                new LocalCapture { ComponentLabel = "U7", Pin = "12", CapturedUtc = made }).Collection!;

            WorkbookRecord workbook = WorklogManager.CreateWorkbook(BoardKey, "No video", string.Empty, null)!;
            WorklogEntryRecord entry = WorklogManager.AddEntry(
                workbook.Id, "Board top", new Avalonia.Rect(0, 0, 1, 1), "Dead VIC", string.Empty, "Note", "Open", [])!;

            var main = new CRT.Main { BoardKeyOverrideForTests = BoardKey };
            typeof(CRT.Main).GetField("thisCollections", Any)!.SetValue(main, store);
            main.Show();

            var editor = new WorklogEntryEditorWindow();
            editor.Initialize(workbook.Id, entry, null);
            editor.Show(main);

            var collectionWindow = new Window();
            collectionWindow.Show(main);

            async Task<string?> AttachAsync()
            {
                var attaching = (Task<string?>)typeof(CRT.Main)
                    .GetMethod("AttachCollectionToWorklogAsync", Any)!
                    .Invoke(main, [collection, collectionWindow])!;
                Dispatcher.UIThread.RunJobs();

                collectionWindow.OwnedWindows.OfType<WorklogAttachCaptureWindow>().Single()
                    .Close(new WorklogAttachCaptureWindow.AttachResult(entry.Id));
                Dispatcher.UIThread.RunJobs();

                return await attaching;
            }

            Assert.Equal(CollectionWorklogAttach.EditorOpen(entry.Id), await AttachAsync());
            Assert.Empty(WorklogManager.GetEntries(workbook.Id).Single().Photos);

            // Its editor closed, it goes in.
            editor.Close();
            Dispatcher.UIThread.RunJobs();
            Assert.NotEqual(CollectionWorklogAttach.EditorOpen(entry.Id), await AttachAsync());
            Assert.Single(WorklogManager.GetEntries(workbook.Id).Single().Photos);

            collectionWindow.Close();
        });
    }
}
